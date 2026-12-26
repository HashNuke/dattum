import { expect, it, vi } from "vitest";
import {
  createAuthoredWorkbook,
  createWorkbook,
  createWorkbookPresenter,
  createWorksheetList,
  parseAddress,
  readStoredCell,
  registerCopyPolicy,
  type StoredValue,
  type CopyTarget,
} from "./src/index.js";
const at = (s: string) => ({ ...parseAddress(s), sheetId: "s" });
const region = { range: "B2:E5", header: true };
function sample(overrides: Record<string, StoredValue> = {}) {
  const values: Record<string, StoredValue> = {
    B2: " Region ",
    C2: "Qty",
    D2: "Price",
    E2: "Amount",
    B3: "East",
    C3: 2,
    D3: 4.5,
    E3: { formula: "C3*D3" },
    B4: "West",
    C4: 4,
    D4: 3,
    E4: { formula: "C4*D4" },
    B5: "East",
    C5: 4,
    D5: 6,
    E5: { formula: "C5*D5" },
    ...overrides,
  };
  const { editor, entry } = createAuthoredWorkbook({
    source: "new",
    formulas: true,
    workbook: createWorkbook(
      [
        {
          id: "s",
          name: "Sales",
          cells: Object.entries(values).map(([key, value]) => ({
            ...at(key),
            value,
          })),
        },
        { id: "t", name: "Stock" },
      ],
      1900,
      [{ ...at("D3"), rows: 3, columns: 2, code: '"$"#,##0.00' }],
    ),
  });
  const p = createWorkbookPresenter(editor, { entry });
  const stored = (s: string) =>
    readStoredCell(editor.getWorkbook().sheets[0], at(s));
  return {
    editor,
    entry,
    p,
    stored,
    open: () => createWorksheetList(p, region),
  };
}
it("filters raw types, keeps original row numbers, writes through sort and undo, never reorders the sheet", () => {
  const { open, p, stored, editor } = sample();
  const view = open();
  const rows = () => view.getSnapshot().rows.map((r) => r.id);
  expect(view.getSnapshot().fields[0]).toMatchObject({
    field: "Region",
    column: "B",
    type: "text",
  });
  expect(view.display(0, 2)).toBe("$4.50");
  expect(view.display(1, 3)).toBe("$12.00");
  expect(view.getSnapshot().rows[1].values[3]).toBe(12);
  view.sort("Qty");
  view.sort("Qty");
  expect(rows()).toEqual(["4", "5", "3"]);
  view.filter({ field: "Region", op: "equals", value: "East" });
  view.filter({ field: "Price", op: "gt", value: 4 });
  expect(rows()).toEqual(["5", "3"]);
  view.select({ row: 0, column: 2 });
  view.begin();
  expect(() => view.commit("$3.00")).toThrow(/number/);
  expect(view.getSnapshot().editing).toBe(true);
  view.commit("3");
  expect(view.getSnapshot().notice).toMatch(/5.*hidden/);
  expect(stored("D5")).toBe(3);
  expect(stored("D3")).toBe(4.5);
  expect(rows()).toEqual(["3"]);
  expect(editor.getWorkbook().revision).toBe(1);
  view.clear();
  expect(view.display(1, 3)).toBe("$12.00");
  p.undo();
  expect(view.display(1, 3)).toBe("$24.00");
  expect(p.getSnapshot().selection).toEqual({ row: 0, column: 0 });
  view.dispose();
  view.dispose();
  p.redo();
  expect(stored("D5")).toBe(3);
});
it("allows typed literals and exact booleans in headerless ranges with sparse blanks", () => {
  const { p, stored } = sample({ F3: true, F5: false });
  const view = createWorksheetList(p, { range: "b3:f5", header: false });
  expect(view.getSnapshot().fields.map((f) => f.field)).toEqual([
    "B",
    "C",
    "D",
    "E",
    "F",
  ]);
  view.sort("F");
  expect(view.getSnapshot().rows.map((r) => r.id)).toEqual(["5", "3", "4"]);
  view.select({ row: 0, column: 0 });
  view.begin();
  view.commit("=3+4");
  expect(stored("B5")).toBe("=3+4");
  expect(view.copy()).toBe("'=3+4");
  view.filter({ field: "F", op: "blank" });
  view.select({ row: 0, column: 4 });
  view.begin();
  view.commit("true");
  expect(stored("F4")).toBe(true);
  expect(view.getSnapshot().rows).toHaveLength(0);
});
it("distinguishes calculated, error, empty and mixed fields while other keys remain usable", () => {
  const { open } = sample({
    B4: 1,
    C3: "",
    C4: "",
    C5: "",
    D3: { error: "#REF!" },
    E4: { formula: "1/0" },
  });
  const view = open();
  for (const [i, why] of [/mixed/i, /empty/i, /error/i, /formula/i].entries()) {
    const { field, blocked } = view.getSnapshot().fields[i];
    expect(blocked).toMatch(why);
    view.select({ row: 1, column: i });
    expect(() => view.sort(field)).toThrow(why);
    expect(() => view.filter({ field, op: "blank" })).toThrow(why);
    expect(() => view.begin()).toThrow(why);
  }
  expect(view.display(0, 2)).toBe("#REF!");
  expect(view.display(1, 3)).toBe("#DIV/0!");
});
it("authorizes physical coordinates before formatting, applies display changes and keeps formula sources private", () => {
  const { open, p } = sample();
  const view = open();
  const render = vi.fn(() => "@formatted");
  const stop = p.formatters.register(at("D5"), render);
  view.sort("Price");
  view.sort("Price");
  view.filter({ field: "Region", op: "equals", value: "East" });
  view.select({ row: 0, column: 2 });
  view.select({ row: 1, column: 3 }, true);
  const hits: CopyTarget[] = [];
  const unblock = registerCopyPolicy(p, (t) => {
    hits.push(t);
    return t.row !== 2 || t.column !== 4;
  });
  expect(view.copy).toThrow(/permitted/);
  expect(render).not.toHaveBeenCalled();
  expect(
    hits.map((t) => [t.sheetId, t.row, t.column, t.formulas, t.representation]),
  ).toEqual(
    [
      [4, 3],
      [4, 4],
      [2, 3],
      [2, 4],
    ].map(([r, c]) => ["s", r, c, false, "display"]),
  );
  unblock();
  expect(view.copy()).toBe("'@formatted\t$24.00\r\n$4.50\t$9.00");
  stop();
  expect(view.display(0, 2)).toBe("$6.00");
  registerCopyPolicy(p, () => {
    p.select(at("C4"));
    return true;
  });
  expect(view.copy).toThrow(/changed/i);
});
it("keeps worksheet copy limits even when the visible area is sparse", () => {
  const { p } = sample({ B10001: "Z" });
  const view = createWorksheetList(p, { range: "B1:B10001", header: false });
  view.select({ row: 10000, column: 0 }, true);
  expect(view.copy).toThrow(/10,000/);
  p.formatters.register({ sheetId: "s", column: 1 }, () => "字".repeat(64000));
  view.select({ row: 0, column: 0 });
  view.select({ row: 7, column: 0 }, true);
  expect(view.copy).toThrow(/MiB/);
});
it("checks local bounds, dimensions and header requirements without mutating state", () => {
  const { p, editor } = sample();
  const before = editor.getWorkbook();
  for (const range of [
    "B2",
    "B2:E2",
    "E2:B5",
    "B5:E2",
    "B:E",
    "2:5",
    "Stock!B2:E5",
    "B2:XFE5",
    "B2:E6",
    "A1:I100002",
    "A1:JW2",
    "A1:K100001",
    "A1:XFD1048576",
  ])
    expect(
      () => createWorksheetList(p, { range, header: true }),
      range,
    ).toThrow();
  expect(() =>
    createWorksheetList(p, { ...region, header: 1 as unknown as boolean }),
  ).toThrow();
  expect(() =>
    createWorksheetList(createWorkbookPresenter(editor), region),
  ).toThrow(/unavailable/);
  expect(() => createWorksheetList({ ...p }, region)).toThrow(/unavailable/);
  for (const B2 of [
    "",
    "  ",
    "  qty",
    12,
    { formula: "C3*2" },
    "a".repeat(129),
  ])
    expect(() => sample({ B2 }).open()).toThrow(/header/i);
  expect(editor.getWorkbook()).toBe(before);
});
it("detects merges on opening and while active even if the overlap is partial", () => {
  const { editor, open } = sample();
  const v = open();
  editor.applyLayout(0, [{ ...at("E4"), kind: "merge", rows: 1, columns: 2 }]);
  expect(open).toThrow(/merged/i);
  expect(v.getSnapshot()).toMatchObject({ status: "retired", rows: [] });
  editor.undo();
  expect(v.copy).toThrow();
});
it("invalidates even same-shape changes to structure and headers, and key schema changes", () => {
  for (const change of [
    "structure",
    "header",
    "type",
    "formula",
    "sheet",
    "paste",
    "draft",
    "closed",
  ]) {
    const { open, editor, p, entry } = sample({ B11: "Outside" });
    const view = open();
    view.begin();
    if (change === "structure")
      editor.commitReferences(
        editor.previewReferences({
          kind: "insert",
          axis: "row",
          before: 9,
          sheetId: "s",
          revision: 0,
        }).token,
      );
    if (change === "header")
      editor.apply(0, [{ ...at("C2"), value: "Quantity" }]);
    if (change === "type") entry.apply(0, at("C3"), "red");
    if (change === "formula") entry.applyFormula(0, at("C3"), "1+1");
    if (change === "sheet") p.activate("t");
    if (change === "paste") expect(p.previewPaste("1")).toBe(true);
    if (change === "draft") p.draft("new");
    if (change === "closed") p.dispose();
    expect(view.getSnapshot(), change).toMatchObject({
      status: "retired",
      rows: [],
      editing: false,
    });
    expect(() => view.commit("unexpected")).toThrow();
    expect(view.copy).toThrow();
    expect(view.cancel).not.toThrow();
    expect(view.dispose).not.toThrow();
    if (["draft", "paste", "closed"].includes(change)) expect(open).toThrow();
  }
});
it("rejects intervening edits and detaches cleanly during reentrant validation", () => {
  const { open, editor, p, stored } = sample();
  const view = open();
  view.begin();
  editor.apply(0, [{ ...at("C3"), value: 4 }]);
  expect(() => view.commit("West")).toThrow(/changed/);
  expect(view.getSnapshot().editing).toBe(true);
  view.cancel();
  view.begin();
  const stop = editor.registerValidator(() => {
    expect(() => view.commit("bad")).toThrow(/progress/);
    expect(() => p.select(at("D2"))).toThrow(/progress/);
    return [{ field: "B3", message: "Try again", code: "rejected" }];
  });
  expect(() => view.commit("South")).toThrow(/Try again/);
  expect(view.getSnapshot().editing).toBe(true);
  stop();
  view.commit("South");
  expect(stored("B3")).toBe("South");
});
it("replaces stored empty strings in otherwise typed columns without changing precision or percentage scale", () => {
  const { p, stored } = sample({ C3: "", F3: "", F4: true, F5: false });
  const list = createWorksheetList(p, { range: "B3:F5", header: false });
  list.select({ row: 0, column: 1 });
  list.begin();
  list.commit("1.2345678901234567");
  expect(stored("C3")).toBe(1.2345678901234567);
  list.select({ row: 0, column: 4 });
  list.begin();
  list.commit("true");
  expect(stored("F3")).toBe(true);
  p.undo();
  expect(stored("F3")).toBe("");
});
it("never writes after a validator closes or invalidates the list", () => {
  for (const dispose of [true, false]) {
    const { open, editor, p, stored } = sample();
    const list = open();
    const stop = editor.registerValidator(() => {
      if (dispose) list.dispose();
      else p.formatters.configure("fr-FR");
      return [];
    });
    list.begin();
    expect(() => list.commit("North")).toThrow(/changed|closed/i);
    expect(stored("B3")).toBe("East");
    expect(editor.canUndo()).toBe(false);
    stop();
    expect(list.getSnapshot().status).toBe(dispose ? "disposed" : "retired");
  }
});
it("retains a scalar projection across unrelated edits, including edits in the same row, but checks draft revisions", () => {
  const { p, editor } = sample();
  const view = createWorksheetList(p, { range: "B2:D5", header: true });
  view.sort("Price");
  view.filter({ field: "Qty", op: "gt", value: 1 });
  const visible = view.getSnapshot().rows;
  view.begin();
  editor.apply(0, [{ ...at("J3"), value: 9 }]);
  expect(view.getSnapshot().rows).toBe(visible);
  expect(() => view.commit("North")).toThrow(/changed/);
  view.cancel();
  editor.apply(1, [{ ...at("J888"), value: 3 }]);
  expect(view.getSnapshot().rows).toBe(visible);
  editor.apply(2, [{ ...at("D3"), value: 40 }]);
  expect(view.getSnapshot().rows).not.toBe(visible);
  expect(view.display(2, 2)).toBe("$40.00");
});
it("refreshes external precedents and local formats without freezing calculated output", () => {
  const { open, editor, p } = sample({ E3: { formula: "H3+2" }, H3: 1 });
  const v = open();
  expect(v.getSnapshot().rows[0].values[3]).toBe(3);
  editor.apply(0, [{ ...at("H3"), value: 2 }]);
  expect(v.getSnapshot().rows[0].values[3]).toBe(4);
  expect(v.display(0, 3)).toBe("$4.00");
  const rows = v.getSnapshot().rows;
  p.formatters.register(at("E3"), () => "Custom");
  expect(v.getSnapshot().rows).toBe(rows);
  expect(v.display(0, 3)).toBe("Custom");
});

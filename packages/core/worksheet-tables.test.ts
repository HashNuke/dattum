import { expect, it } from "vitest";
import {
  createAuthoredWorkbook,
  createWorkbook,
  createWorkbookPresenter,
  createWorksheetTables,
  parseAddress,
  readStoredCell,
  type StoredValue,
} from "./src/index.js";

const at = (s: string) => ({ ...parseAddress(s), sheetId: "s" });
const product = { left: "Units", right: "Unit price" };
const request = { name: "Orders", range: "B2:E4", product };
function sample(patch: Record<string, StoredValue> = {}) {
  const values: Record<string, StoredValue> = {
    B2: "Product",
    C2: "Units",
    D2: "Unit price",
    E2: "Amount",
    B3: "Tea",
    C3: 2,
    D3: 4.5,
    B4: "Coffee",
    C4: 3,
    D4: 6,
    F5: "Neighbor",
    ...patch,
  };
  const { editor, entry } = createAuthoredWorkbook({
    source: "new",
    formulas: true,
    workbook: createWorkbook([
      {
        id: "s",
        name: "Sales",
        cells: Object.entries(values).map(([s, value]) => ({
          ...at(s),
          value,
        })),
      },
      { id: "inv", name: "Inventory" },
    ]),
  });
  const p = createWorkbookPresenter(editor, { entry });
  const stored = (s: string) =>
    readStoredCell(editor.getWorkbook().sheets[0], at(s));
  const result = (s: string) => p.getSnapshot().calculated!(at(s));
  const tools = createWorksheetTables(p);
  return { editor, entry, p, stored, result, tools };
}

it("reviews a finite rectangle, fills the last column, appends at the physical row and restores exact IDs through history", () => {
  const { editor, p, stored, result, tools } = sample();
  expect(tools.headers("b2:e4")).toEqual([
    "Product",
    "Units",
    "Unit price",
    "Amount",
  ]);
  const plan = tools.review(request);
  expect(Object.isFrozen(plan)).toBe(true);
  expect(plan).toMatchObject({
    name: "Orders",
    range: "B2:E4",
    sheet: "Sales",
    records: 2,
    fill: 2,
  });
  expect(plan.fields.map((f) => [f.name, f.type])).toEqual([
    ["Product", "text"],
    ["Units", "number"],
    ["Unit price", "number"],
    ["Amount", "product"],
  ]);
  expect(editor.getWorkbook().revision).toBe(0);
  expect(plan.create()).toBe(1);
  expect(plan.create).toThrow(/changed/i);
  const original = editor.getWorkbook().tables![0];
  expect(result("E3")).toBe(9);
  expect(result("E4")).toBe(18);
  expect(tools.names()).toEqual(["Orders"]);
  const table = tools.inspect("orders");
  expect(table).toMatchObject({
    range: "B2:E4",
    target: "B5:E5",
    name: "Orders",
    records: 2,
    blocked: undefined,
  });
  expect(table.append(["Juice", "5", "3.5"])).toBe(2);
  expect(stored("E5")).toEqual({ formula: "C5*D5" });
  expect(result("E5")).toBe(17.5);
  expect(stored("F5")).toBe("Neighbor");
  const expanded = editor.getWorkbook().tables![0];
  expect(expanded.ids.slice(0, 2)).toEqual(original.ids);
  expect(() => table.append(["Again", "1", "1"])).toThrow(/changed/i);
  editor.apply(2, [{ ...at("C5"), value: 6 }]);
  expect(result("E5")).toBe(21);
  p.undo();
  expect(result("E5")).toBe(17.5);
  p.undo();
  expect(editor.getWorkbook().tables![0]).toBe(original);
  expect(stored("E5")).toBeUndefined();
  p.undo();
  expect(stored("E3")).toBeUndefined();
  expect(tools.names()).toEqual([]);
  p.redo();
  expect(editor.getWorkbook().tables![0]).toBe(original);
  p.redo();
  expect(editor.getWorkbook().tables![0]).toBe(expanded);
  p.undo();
  expect(editor.getWorkbook().tables![0].ids).toBe(original.ids);
});
it("accepts matching products, protects totals and names the exact address obstructing expansion", () => {
  const { tools, editor, stored } = sample({
    E3: { formula: "C3*D3" },
    E4: { formula: "C4*D4" },
    E5: { formula: "SUM(E3:E4)" },
  });
  const plan = tools.review(request);
  expect(plan.fill).toBe(0);
  plan.create();
  const t = tools.inspect("Orders");
  expect(t.blocked).toMatch(/E5/);
  expect(() => t.append(["Tea", "2", "3"])).toThrow(/E5/);
  expect(editor.getWorkbook().revision).toBe(1);
  expect(stored("E5")).toEqual({ formula: "SUM(E3:E4)" });
  expect(() => tools.review({ ...request, name: "Other" })).toThrow(/overlap/i);
  t.select();
  expect(editor.getWorkbook().revision).toBe(1);
  expect(() => t.select()).toThrow(/changed/i);
});
it("treats text as literal, parses numeric and Boolean fields explicitly, grows a sheet and rejects invalid records", () => {
  const { p, tools, stored, editor } = sample({
    D2: "Active",
    D3: true,
    D4: false,
  });
  tools.review({ name: "Stock", range: "B2:D4" }).create();
  const table = tools.inspect("Stock");
  for (const values of [
    ["", "2", "true"],
    ["Cake", "  ", "true"],
    ["Cake", "0x20", "true"],
    ["Cake", "12", "1"],
    ["Cake", "1.5"],
    ["Cake", "1.5", "false", "extra"],
  ])
    expect(() => table.append(values)).toThrow();
  expect(editor.getWorkbook().revision).toBe(1);
  table.append(["=3+4", "12.5", "TRUE"]);
  expect(stored("B5")).toBe("=3+4");
  expect(stored("C5")).toBe(12.5);
  expect(stored("D5")).toBe(true);
  const stock = tools.inspect("Stock");
  stock.select();
  expect(p.getSnapshot().range).toEqual({
    row: 1,
    column: 1,
    rows: 4,
    columns: 3,
  });
  tools.inspect("Stock").append(["007", "1", "false"]);
  expect(editor.getWorkbook().sheets[0].rows).toBe(6);
  expect(stored("B6")).toBe("007");
});
it("blocks mixed, untrusted, missing, occupied or unsupported input before creating a table", () => {
  for (const patch of [
    { C3: "2" },
    { C3: false },
    { C3: { error: "#REF!" } },
    { B4: { formula: '"Tea"' } },
    { E3: 7 },
    { E3: "" },
    { E3: { formula: "C3*D3", cached: 9 } },
    { E3: { formula: "$C3*D3" } },
    { C2: "Units " },
    { D2: "units" },
    { B2: "Bad[header]" },
    { D2: "_x001f_" },
    { B2: "Bad\tvalue" },
    { C3: 1e300, D3: 1e300 },
  ] as Record<string, StoredValue>[]) {
    const { tools, editor } = sample(patch);
    expect(() => tools.review(request), JSON.stringify(patch)).toThrow();
    expect(editor.canUndo()).toBe(false);
  }
  const { tools, p, editor } = sample();
  for (const name of ["A1", "R", "Test table", "", "R2C4", "_x000a_"])
    expect(() => tools.review({ ...request, name })).toThrow();
  for (const range of ["E4:B2", "B2:E2", "B2:E8", "B:E", "s!B2:E4", "B1:E2"])
    expect(() => tools.review({ ...request, range })).toThrow();
  expect(() => tools.review({ range: "B2:E4", name: "Blank" })).toThrow(
    /Amount/,
  );
  expect(() => createWorksheetTables({ ...p })).toThrow();
  expect(() =>
    createWorksheetTables(createWorkbookPresenter(editor)),
  ).toThrow();
});
it("blocks overlapping merges, duplicates and append into a merge", () => {
  const { tools, editor } = sample({ H2: "Other", H3: 1 });
  editor.applyLayout(0, [{ kind: "merge", ...at("E4"), rows: 1, columns: 2 }]);
  expect(() => tools.review(request)).toThrow(/merge/i);
  editor.undo();
  tools.review(request).create();
  expect(() => tools.review({ name: "orders", range: "H2:H3" })).toThrow(
    /duplicate/i,
  );
  editor.applyLayout(editor.getChangeRevision(), [
    { kind: "merge", ...at("B5"), rows: 1, columns: 2 },
  ]);
  const t = tools.inspect("Orders");
  expect(t.blocked).toMatch(/merge/i);
  expect(() => t.append(["Tea", "2", "3"])).toThrow(/merge/i);
});
it("expires previews on changed selection, edited data, mode, worksheet and disposal", () => {
  for (const change of [
    "cell",
    "selection",
    "sheet",
    "draft",
    "paste",
    "closed",
    "disposed",
  ]) {
    const { editor, p, tools } = sample();
    const plan = tools.review(request);
    if (change === "cell") editor.apply(0, [{ ...at("B4"), value: "East" }]);
    if (change === "selection") p.select(at("C3"));
    if (change === "sheet") {
      p.activate("inv");
      expect(tools.names()).toEqual([]);
    }
    if (change === "draft") p.draft("new");
    if (change === "paste") p.previewPaste("2");
    if (change === "disposed") tools.dispose();
    if (change === "closed") p.dispose();
    expect(plan.create, change).toThrow();
    expect(editor.getWorkbook().tables?.length ?? 0).toBe(0);
    tools.dispose();
    tools.dispose();
  }
});
it("rechecks view state after host validators on define and append, without retaining controllers in undo", () => {
  for (const append of [true, false]) {
    const { p, tools, editor } = sample();
    const plan = tools.review(request);
    if (append) plan.create();
    const run = append
      ? () => tools.inspect("Orders").append(["Jam", "1", "2"])
      : plan.create;
    const stop = editor.registerValidator(() => {
      expect(() => p.select(at("G7"))).toThrow(/progress/);
      tools.dispose();
      return [];
    });
    const before = editor.getWorkbook();
    expect(run).toThrow(/closed|disposed|changed/i);
    expect(editor.getWorkbook()).toBe(before);
    stop();
    if (append) {
      p.undo();
      p.redo();
      expect(editor.getWorkbook().tables).toHaveLength(1);
    }
  }
});
it("detects reentrant sheet changes or disposal at the end of a selection", () => {
  for (const close of [true, false]) {
    const { p, tools } = sample();
    tools.review(request).create();
    const t = tools.inspect("Orders");
    const stop = p.subscribe(() => {
      if (p.getSnapshot().band.count === 12) {
        if (close) tools.dispose();
        else p.activate("inv");
      }
    });
    expect(t.select).toThrow(/changed|closed/i);
    stop();
  }
});
it("can locate and repair a table after a user clears a typed input", () => {
  const { p, tools, stored } = sample();
  tools.review(request).create();
  p.select(at("B3"));
  p.draft("");
  p.commit();
  expect(stored("B3")).toBeUndefined();
  const t = tools.inspect("Orders");
  expect(t.blocked).toMatch(/B3/);
  expect(t.range).toBe("B2:E4");
  expect(() => t.append(["Product", "1", "2"])).toThrow(/B3/);
  t.select();
  expect(p.getSnapshot().range).toEqual({
    row: 1,
    column: 1,
    rows: 3,
    columns: 4,
  });
  p.undo();
  expect(tools.inspect("Orders").blocked).toBeUndefined();
});
it("checks header text for XML controls and malformed Unicode before a table becomes exportable", () => {
  for (const B2 of ["Bad\u0001header", "Bad\ud800", "Bad\ufffe", "Bad\uffff"]) {
    const { tools } = sample({ B2 });
    expect(() => tools.review(request)).toThrow(/header/);
  }
  expect(sample({ B2: "🫖 Tea" }).tools.review(request).fields[0].name).toBe(
    "🫖 Tea",
  );
});

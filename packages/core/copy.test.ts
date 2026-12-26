import { it, expect } from "vitest";
import {
  createWorkbook,
  createSpreadsheet,
  createWorkbookPresenter,
  createRecordPresenter,
  createGridPresenter,
  createDataGrid,
  copySelection,
  copyWorksheetText,
  createCalculation,
  type CopyTarget,
  registerCopyPolicy,
} from "./src/index.js";
const a = { row: 0, column: 0 };
function workbook() {
  const book = createWorkbook([
    {
      id: "s",
      name: "Inventory",
      cells: [
        { ...a, value: '<img>,"x"\nline' },
        { row: 0, column: 1, value: false },
        { row: 1, column: 0, value: 0 },
        { row: 1, column: 1, value: { formula: "SECRET", cached: 42 } },
        { row: 2, column: 0, value: "  =sum(A1)" },
        { row: 3, column: 0, value: { formula: "PRIVATE" } },
      ],
    },
  ]);
  return createWorkbookPresenter(createSpreadsheet({ workbook: book }));
}
it("serializes reversed ranges, protects formula source and escapes markup", () => {
  const p = workbook();
  p.select({ row: 1, column: 1 });
  p.extend(a);
  expect(copySelection(p, { format: "csv", headers: true }).text).toBe(
    'A,B\r\n"<img>,""x""\nline",FALSE\r\n0,42',
  );
  expect(copySelection(p, { format: "html" }).text).toContain("&lt;img&gt;");
  expect(copySelection(p).text).not.toContain("SECRET");
  expect(() => copySelection(p, { formulas: true })).toThrow(/permitted/);
  const off = registerCopyPolicy(p, (permission) => permission.sheetId === "s");
  expect(copySelection(p, { formulas: true, safe: false }).text).toContain(
    "=SECRET",
  );
  off();
  off();
  p.select({ row: 3, column: 0 });
  expect(copySelection(p).text).not.toContain("PRIVATE");
  p.select({ row: 2, column: 0 });
  p.extend({ row: 2, column: 1 });
  expect(copySelection(p).text).toBe("'  =sum(A1)\t");
  const typed = JSON.parse(
    copySelection(p, { format: "json", representation: "raw" }).text,
  );
  expect(typed.rows[0]).toEqual([
    { type: "text", value: "  =sum(A1)" },
    { type: "blank" },
  ]);
});
it("copies disjoint IDs in sorted order and denies partial disclosures", () => {
  const p = createRecordPresenter(
    createDataGrid({
      strict: true,
      columns: [
        { field: "x", title: "X", type: "number", nullable: true },
        {
          field: "y",
          title: "Y",
          type: "singleSelect",
          options: [{ id: "a", label: "Alpha" }],
        },
      ],
      rows: [
        { id: "z", x: null, y: "a" },
        { id: "b", x: 0, y: "a" },
        { id: "c", x: 1, y: "a" },
      ],
    }),
  );
  p.extend({ id: "b", field: "y" });
  p.sort("x");
  expect(copySelection(p).text).toBe("0\tAlpha\r\n\tAlpha");
  expect(copySelection(p, { representation: "raw" }).text).toBe("0\ta\r\n\ta");
  const off = registerCopyPolicy(p, (t) => t.id !== "z");
  expect(() => copySelection(p)).toThrow(/permitted/);
  off();
  expect(
    JSON.parse(copySelection(p, { format: "json", representation: "raw" }).text)
      .rows[1][0],
  ).toEqual({ type: "null", value: null });
});
it("includes unmounted cells, blocks oversize data and empty selections", () => {
  const p = workbook();
  p.extend({ row: 9999, column: 0 });
  expect(copySelection(p).rows).toBe(10000);
  p.extend({ row: 10000, column: 0 });
  expect(() => copySelection(p)).toThrow(/10,000/);
  const empty = createRecordPresenter(
    createDataGrid({
      strict: true,
      columns: [{ field: "x", title: "X", type: "text" }],
      rows: [],
    }),
  );
  expect(() => copySelection(empty)).toThrow(/empty/i);
  const huge = createGridPresenter(
    createSpreadsheet({
      rows: 1,
      columns: 1,
      initialData: [["🥭".repeat(300000)]],
    }),
  );
  expect(() => copySelection(huge)).toThrow(/MiB/);
});
it("guards formula-like raw error strings", () => {
  const book = createWorkbook([
    { id: "s", name: "Inventory", cells: [{ ...a, value: { error: "=1+1" } }] },
  ]);
  const p = createWorkbookPresenter(createSpreadsheet({ workbook: book }));
  expect(copySelection(p, { representation: "raw" }).text).toBe("'=1+1");
});
it("copies an internally consistent selection in an earlier editor listener", () => {
  const editor = createDataGrid({
    columns: [{ field: "x", title: "X" }],
    rows: [
      { id: "z", x: "Zed" },
      { id: "a", x: "Ava" },
    ],
  });
  let text = "";
  editor.subscribe(() => {
    text = copySelection(p).text;
  });
  const p = createGridPresenter(editor);
  p.send({ type: "sort", field: "x" });
  expect(text).toBe("Zed");
});

it("copies workbook text with the same displays and ordered policy targets as full export", () => {
  const view = workbook();
  view.select({ row: 3, column: 1 });
  view.extend(a);
  const calls: CopyTarget[] = [];
  registerCopyPolicy(view, (t) => {
    expect(Object.isFrozen(t)).toBe(true);
    calls.push(t);
    return true;
  });
  for (const format of ["csv", "tsv"] as const) {
    const expected = copySelection(view, { format });
    const targets = calls.splice(0);
    expect(copyWorksheetText(view, format)).toStrictEqual(expected);
    expect(calls.splice(0)).toStrictEqual(targets);
    expect(expected.text).toContain("'  =sum(A1)");
    expect(expected.text).not.toContain("SECRET");
  }
  expect(() => copyWorksheetText(view, "json" as "tsv")).toThrow(
    "Invalid copy settings",
  );
  registerCopyPolicy(view, (t) => t.row !== 1);
  expect(() => copyWorksheetText(view)).toThrow("Copy not permitted");
  view.dispose();
});
it("copies calculated values with number formats and detects stale selections", () => {
  const editor = createSpreadsheet({
    workbook: createWorkbook([
      {
        id: "s",
        name: "Sales",
        cells: [
          { ...a, value: 0.125 },
          { ...a, column: 1, value: { formula: "A1*2", cached: 12 } },
          { ...a, column: 2, value: { error: "=BAD" } },
        ],
      },
    ]),
  });
  editor.applyFormats(0, [
    { sheetId: "s", row: 0, column: 0, rows: 1, columns: 2, code: "0.0%" },
  ]);
  const plain = createWorkbookPresenter(editor);
  const live = createWorkbookPresenter(editor, {
    calculate: createCalculation,
  });
  for (const view of [plain, live]) view.extend({ ...a, column: 2 });
  expect(copyWorksheetText(plain).text).toBe("12.5%\tStale\t'=BAD");
  expect(copyWorksheetText(live, "csv").text).toBe("12.5%,25.0%,'=BAD");
  registerCopyPolicy(live, () => {
    live.select(a);
    return true;
  });
  expect(() => copyWorksheetText(live)).toThrow("Selection changed");
  live.dispose();
  plain.dispose();
});
it("rejects merged, oversized or non-workbook native copies", () => {
  const editor = createSpreadsheet({
    workbook: createWorkbook([
      {
        id: "s",
        name: "Sales",
        cells: [{ ...a, value: "🥭".repeat(300000) }],
      },
    ]),
  });
  const p = createWorkbookPresenter(editor);
  expect(() => copyWorksheetText(p)).toThrow(/MiB/);
  p.extend({ ...a, row: 10000 });
  expect(() => copyWorksheetText(p)).toThrow(/10,000/);
  p.select(a);
  editor.applyLayout(0, [
    { kind: "merge", sheetId: "s", ...a, rows: 1, columns: 2 },
  ]);
  expect(() => copyWorksheetText(p)).toThrow(/merged/);
  const sheet = createGridPresenter(createSpreadsheet({ rows: 2, columns: 2 }));
  expect(() => copyWorksheetText(sheet as unknown as typeof p)).toThrow(
    /workbook/i,
  );
  p.dispose();
  sheet.dispose();
});
it("shares calculated and custom displays while keeping missing formula caches private", () => {
  const editor = createSpreadsheet({
    workbook: createWorkbook([
      {
        id: "s",
        name: "Sales",
        cells: [
          { ...a, value: { formula: "1+2" } },
          { ...a, column: 1, value: { formula: "1+2", cached: 3 } },
          { ...a, column: 2, value: true },
          { ...a, column: 3, value: { error: "#VALUE!" } },
        ],
      },
    ]),
  });
  const p = createWorkbookPresenter(editor);
  p.extend({ row: 0, column: 3 });
  expect(p.project(1, 4).rows[0].cells[0].text).toBe("=1+2");
  expect(copyWorksheetText(p).text).toBe("\t3\tTRUE\t#VALUE!");
  p.formatters.register({ sheetId: "s", column: 1 }, ({ value }) =>
    value === undefined ? "hidden" : String(value) + " units",
  );
  for (const phase of ["3 units", "hidden"]) {
    const values = p.project(1, 4).rows[0].cells;
    expect(values[1].text).toBe(phase);
    expect(copyWorksheetText(p)).toEqual(copySelection(p));
    expect(copyWorksheetText(p).text).toBe("\t" + phase + "\tTRUE\t#VALUE!");
    editor.apply(editor.getChangeRevision(), [
      { ...a, sheetId: "s", row: 1, value: 1 },
    ]);
  }
  p.dispose();
});

it("measures multi-byte selections at the exact 1 MiB boundary", () => {
  for (const extra of ["", "!"]) {
    const value = "🥭".repeat(262144) + extra;
    const view = createGridPresenter(
      createSpreadsheet({ rows: 1, columns: 1, initialData: [[value]] }),
    );
    if (extra) expect(() => copySelection(view)).toThrow(/1 MiB/);
    else expect(copySelection(view).text).toBe(value);
    view.dispose();
  }
});

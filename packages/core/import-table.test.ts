import { expect, it } from "vitest";
import {
  createWorkbook,
  createWorkbookEditor,
  readStoredCell,
  restoreWorkbook,
  withImportedTable,
  type StoredValue,
  type TableDefinition,
} from "./src/index.js";

const definition = {
  name: "SalesData",
  sheetId: "s",
  row: 0,
  column: 0,
  rows: 2,
  columns: 3,
  product: { field: "Amount", left: "Units", right: "Price" },
};
const headings = ["Units", "Price", "Amount"];
const saved = { formula: "A2*B2", cached: 55 };

function draft(row: StoredValue[], headers = headings) {
  return createWorkbook([
    {
      id: "s",
      name: "Sales",
      visibility: "hidden",
      cells: [headers, row].flatMap((values, r) =>
        values.map((value, column) => ({ row: r, column, value })),
      ),
    },
    {
      id: "stock",
      name: "Stock",
      cells: [{ row: 0, column: 0, value: "Product" }],
    },
  ]);
}

it("binds a product at revision zero without altering stored cells or caches", () => {
  const base = restoreWorkbook({
    ...draft([2, 4.5, saved]),
    sourceHiddenSheets: { hidden: 1, veryHidden: 0 },
  });
  const config = structuredClone(definition);
  const result = withImportedTable(base, config);
  config.product.right = "Changed";
  expect(result.sheets).toBe(base.sheets);
  expect(result.sourceHiddenSheets).toBe(base.sourceHiddenSheets);
  expect(base.tables).toBeUndefined();
  expect(result.revision).toBe(0);
  expect(result.contentRevision).toBeUndefined();
  expect(result.tables).toEqual([
    { ...definition, fields: headings, ids: ["SalesData:0:1"] },
  ]);
  expect(Object.isFrozen(result.tables![0].product)).toBe(true);
  expect(readStoredCell(result.sheets[0], { row: 1, column: 2 })).toEqual(
    saved,
  );
  expect(restoreWorkbook(structuredClone(result))).toStrictEqual(result);
  expect(restoreWorkbook(result)).toBe(result);
  const editor = createWorkbookEditor(base);
  editor.defineTable(0, definition);
  const edited = editor.getWorkbook();
  expect(edited.tables).toEqual([
    { ...result.tables![0], ids: ["SalesData:1:1"] },
  ]);
  expect(() => withImportedTable(edited, definition)).toThrow(/revision/i);
});

it("rejects a missing or incorrect calculated column instead of repairing it", () => {
  const missing = draft([2, 4.5]);
  for (const book of [
    missing,
    draft([2, 4.5, 9]),
    draft([2, 4.5, { formula: "B2*A2", cached: 9 }]),
    draft(["2", 4.5, saved]),
    draft([2, false, saved]),
    draft([2, 4.5, saved], ["Units", "units", "Amount"]),
  ]) {
    expect(() => withImportedTable(book, definition)).toThrow();
    expect(book.tables).toBeUndefined();
  }
  const editor = createWorkbookEditor(missing);
  editor.defineTable(0, definition);
  expect(
    readStoredCell(editor.getWorkbook().sheets[0], { row: 1, column: 2 }),
  ).toEqual({ formula: "A2*B2" });
  expect(
    readStoredCell(missing.sheets[0], { row: 1, column: 2 }),
  ).toBeUndefined();
});

it("isolates rejected definitions and validates the whole incoming snapshot", () => {
  const data = draft([2, 4.5, saved]);
  const first = withImportedTable(structuredClone(data), definition);
  const stock = {
    name: "Inventory",
    sheetId: "stock",
    row: 0,
    column: 0,
    columns: 1,
    rows: 2,
  };
  for (const invalid of [
    { ...stock, name: "salesDATA" },
    { ...stock, sheetId: "s" },
    { ...stock, rows: 100002 },
    { ...stock, columns: 257 },
    { ...stock, rows: 10001, columns: 100 },
    { ...stock, rows: 1 },
    { ...stock, sheetId: "missing" },
    { ...stock, name: "A1" },
  ])
    expect(() => withImportedTable(first, invalid)).toThrow();
  const next = withImportedTable(first, stock);
  expect(next.tables?.[0]).toBe(first.tables?.[0]);
  expect(first.tables).toHaveLength(1);
  expect(next.tables?.map((t) => t.ids)).toEqual([
    ["SalesData:0:1"],
    ["Inventory:0:1"],
  ]);
  expect(next.sheets).toBe(first.sheets);
  expect(() =>
    withImportedTable({ ...data, revision: 1, contentRevision: 0 }, definition),
  ).toThrow(/revision/i);
  expect(() =>
    withImportedTable({ ...data, revision: -1 }, definition),
  ).toThrow();
  const merged = restoreWorkbook({
    ...data,
    layout: [
      {
        kind: "merge",
        sheetId: "stock",
        row: 1,
        column: 0,
        rows: 1,
        columns: 2,
      },
    ],
  });
  expect(() => withImportedTable(merged, stock)).toThrow(/merge/);
});

it("attaches up to 32 tables with stable row IDs and shared worksheet blocks", () => {
  const start = createWorkbook([
    {
      id: "s",
      name: "Sample",
      cells: Array.from({ length: 33 }, (_, column) => ({
        row: 7,
        column,
        value: "Count",
      })),
    },
  ]);
  const binding = (column: number): TableDefinition => ({
    name: "Sample_" + column,
    sheetId: "s",
    row: 7,
    column,
    rows: 3,
    columns: 1,
  });
  let book = start;
  for (let i = 0; i < 32; i++) {
    book = withImportedTable(book, binding(i));
    expect(book.sheets).toBe(start.sheets);
    expect(book.tables?.[i].ids).toEqual([
      "Sample_" + i + ":0:8",
      "Sample_" + i + ":0:9",
    ]);
  }
  expect(() => withImportedTable(book, binding(32))).toThrow();
  expect(book.tables).toHaveLength(32);
  expect(restoreWorkbook(structuredClone(book))).toStrictEqual(book);
});

it("requires saved IDs when restoring a binding, even at revision zero", () => {
  const bound = withImportedTable(draft([2, 4.5, saved]), definition);
  const table = bound.tables![0];
  for (const ids of [
    undefined,
    null,
    0,
    [],
    ["SalesData:1:1"],
    ["SalesData:0:2"],
  ]) {
    const broken = { ...table, ids } as typeof table;
    expect(() => restoreWorkbook({ ...bound, tables: [broken] })).toThrow(
      /record ID/,
    );
  }
  expect(restoreWorkbook(structuredClone(bound))).toStrictEqual(bound);
});

import { it, expect } from "vitest";
import {
  createSpreadsheet,
  createWorkbook,
  createDirtyTracker,
  createTableSource,
  readStoredCell,
} from "./src/index.js";
const fields = ["Region", "Product", "Units", "Unit price", "Amount"];
const config = {
  name: "SalesData",
  sheetId: "s",
  row: 0,
  column: 0,
  columns: 5,
  rows: 5,
  product: { field: "Amount", left: "Units", right: "Unit price" },
};
const record = ["West", "Tea", 1, 4.5];
function fixture(headers = fields) {
  const rows = [
    headers,
    ["East", "Tea", 2, 4.5],
    ["East", "Coffee", 1, 6],
    ["West", "Tea", 3, 4.5],
    ["West", "Coffee", 2, 6],
  ];
  return createSpreadsheet({
    workbook: createWorkbook([
      {
        id: "s",
        name: "Sales",
        cells: rows.flatMap((values, row) =>
          values.map((value, column) => ({ row, column, value })),
        ),
      },
    ]),
  });
}
it("binds a calculated table and grows an independent range with stable view identities", () => {
  const e = fixture(),
    d = createDirtyTracker(e);
  e.defineTable(0, config);
  const s = createTableSource(e, "salesdata");
  expect(s.sum("SalesData[Amount]")).toBe(40.5);
  expect(s.read().records[0].values).toEqual(["East", "Tea", 2, 4.5, 9]);
  expect(s.binding()).toMatchObject({ sheetId: "s", rows: 4, fields });
  const id = s.read().records[0].id;
  const sorted = s.read({
    sort: { field: "Units", descending: true },
    filter: { field: "Product", equals: "Tea" },
  });
  expect(sorted.records.map((r) => r.values[0])).toEqual(["West", "East"]);
  expect(sorted.records[1].id).toBe(id);
  s.edit(1, id, "Units", 4);
  expect(s.sum("SalesData[Amount]")).toBe(49.5);
  e.appendTable(2, "SalesData", record);
  expect(s.sum("SalesData[Amount]")).toBe(54);
  expect(s.sum("SalesData[Amount]", 4)).toBe(49.5);
  expect(
    readStoredCell(e.getWorkbook().sheets[0], { row: 5, column: 4 }),
  ).toEqual({ formula: "C6*D6" });
  expect(d.getSnapshot().tables).toBe(true);
  e.undo();
  expect(s.read().records).toHaveLength(4);
  e.redo();
  expect(s.read().records).toHaveLength(5);
  const reopened = createSpreadsheet({
    workbook: structuredClone(e.getWorkbook()),
  });
  const view = createTableSource(reopened, "SalesData");
  expect(view.sum("SalesData[Amount]")).toBe(54);
  s.dispose();
  view.dispose();
});
it("blocks ambiguous headers, invalid table mappings, collisions, stale writes and structural damage", () => {
  expect(() =>
    fixture(["Units", "units", ...fields.slice(2)]).defineTable(0, config),
  ).toThrow();
  const e = fixture();
  expect(() => e.defineTable(0, { ...config, name: "A1" })).toThrow();
  e.defineTable(0, config);
  expect(() => e.defineTable(1, { ...config, name: "Other" })).toThrow();
  expect(() => e.appendTable(0, "SalesData", record)).toThrow();
  expect(() => e.appendTable(1, "SalesData", ["a", "b", "3", 4])).toThrow();
  expect(() =>
    e.apply(1, [{ sheetId: "s", row: 0, column: 0, value: "Changed" }]),
  ).toThrow();
  expect(() =>
    e.applyFormulas(1, [{ sheetId: "s", row: 1, column: 4, formula: "1" }]),
  ).toThrow();
  expect(() =>
    e.previewReferences({
      kind: "insert",
      axis: "row",
      sheetId: "s",
      revision: 1,
      before: 2,
    }),
  ).toThrow(/table/i);
  e.apply(1, [{ sheetId: "s", row: 5, column: 0, value: "Occupied" }]);
  expect(() => e.appendTable(2, "SalesData", record)).toThrow();
  expect(e.getChangeRevision()).toBe(2);
});
it("checks table shape during validator review, keeps history atomic and invalidates abandoned IDs", () => {
  const e = fixture(),
    d = createDirtyTracker(e);
  let denied = true;
  e.registerValidator((_, __, ___, ____, _____, tables) =>
    denied && tables
      ? [{ field: "table", code: "locked", message: "locked" }]
      : [],
  );
  expect(() => e.defineTable(0, config)).toThrow(/locked/);
  denied = false;
  e.defineTable(0, config);
  e.appendTable(1, "SalesData", record);
  const s = createTableSource(e, "SalesData"),
    abandoned = s.read().records.at(-1)!.id;
  denied = true;
  expect(() => e.undo()).toThrow(/locked/);
  expect(s.read().records).toHaveLength(5);
  denied = false;
  e.undo();
  e.appendTable(3, "SalesData", record);
  expect(() => s.edit(4, abandoned, "Units", 5)).toThrow();
  e.undo();
  e.undo();
  expect(d.getSnapshot().dirty).toBe(false);
  e.redo();
  expect(s.read().records).toHaveLength(4);
  s.dispose();
});
it("prevents invalidating a product by clearing its input", () => {
  const e = fixture();
  e.defineTable(0, config);
  expect(() =>
    e.apply(1, [{ sheetId: "s", row: 1, column: 2, value: undefined }]),
  ).toThrow(/operand/);
  expect(() =>
    e.applyLayout(1, [
      { sheetId: "s", row: 1, column: 0, kind: "merge", columns: 2, rows: 1 },
    ]),
  ).toThrow();
});
it("rejects a clone with forged row identities that could alias a later append", () => {
  const e = fixture();
  e.defineTable(0, config);
  const b = e.getWorkbook(),
    table = b.tables![0];
  expect(() =>
    createSpreadsheet({
      workbook: {
        ...b,
        tables: [{ ...table, ids: ["SalesData:2:5", ...table.ids.slice(1)] }],
      },
    }),
  ).toThrow(/record/);
});
it("limits fixed totals to their source operands", () => {
  const e = fixture();
  e.defineTable(0, config);
  const s = createTableSource(e, "SalesData");
  e.appendTable(1, "SalesData", ["West", "Tea", 1e300, 1e100]);
  expect(s.sum("SalesData[Amount]", 4)).toBe(40.5);
  expect(() => s.sum("SalesData[Amount]")).toThrow();
  s.dispose();
});

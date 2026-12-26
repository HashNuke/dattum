import { it, expect } from "vitest";
import { filterRecords } from "./src/index.js";
const rows = [
  { id: "a", values: ["Green Tea", 10, false] },
  { id: "b", values: ["tea", 5, true] },
  { id: "c", values: ["TEA", "10", false] },
  { id: "d", values: [undefined, undefined, undefined] },
];
const fields = ["Item", "Units", "Active"];
it("combines typed predicates while preserving order and row identity", () => {
  const found = filterRecords(rows, fields, [
    { field: "Item", op: "contains", value: "tEa" },
    { field: "Units", op: "gt", value: 5 },
  ]);
  expect(found).toEqual([rows[0]]);
  expect(found[0]).toBe(rows[0]);
  expect(
    filterRecords(rows, fields, [
      { field: "Active", op: "equals", value: false },
    ]),
  ).toEqual([rows[0], rows[2]]);
  expect(
    filterRecords(rows, fields, [{ field: "Units", op: "blank" }]),
  ).toEqual([rows[3]]);
  expect(
    filterRecords(rows, fields, [{ field: "Units", op: "equals", value: 10 }]),
  ).toEqual([rows[0]]);
});
it("validates field names and rejects invalid conditions even for no rows", () => {
  expect(() =>
    filterRecords([], fields, [{ field: "Unknown", op: "blank" }]),
  ).toThrow();
  expect(() =>
    filterRecords([], fields, [{ field: "Units", op: "lt", value: NaN }]),
  ).toThrow();
  expect(() =>
    filterRecords([], fields, [{ field: "Item", op: "contains", value: "" }]),
  ).toThrow();
});

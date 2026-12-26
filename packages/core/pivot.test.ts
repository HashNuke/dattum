import { it, expect } from "vitest";
import {
  createWorkbook,
  createSpreadsheet,
  createTableSource,
  buildPivot,
  type PivotDefinition,
} from "./src/index.js";
function sample(
  data: (string | number | boolean | undefined)[][] = [
    ["East", "Tea", 9],
    ["East", "Coffee", 6],
    ["West", "Tea", 13.5],
    ["West", "Coffee", 12],
  ],
) {
  const e = createSpreadsheet({
    workbook: createWorkbook([
      {
        id: "s",
        name: "Sales",
        cells: [["Region", "Product", "Amount"], ...data].flatMap((a, row) =>
          a.flatMap((value, column) =>
            value === undefined ? [] : [{ value, row, column }],
          ),
        ),
      },
    ]),
  });
  e.defineTable(0, {
    sheetId: "s",
    name: "SalesData",
    row: 0,
    column: 0,
    columns: 3,
    rows: data.length + 1,
  });
  return createTableSource(e, "SalesData");
}
const spec: PivotDefinition = {
  row: "Region",
  column: "Product",
  value: "Amount",
  aggregate: "sum",
};
it("reconciles source, subtotals and contribution IDs across revisions", () => {
  const s = sample(),
    input = s.read(),
    p = buildPivot(input, spec);
  expect(p.total.value).toBe(s.sum("SalesData[Amount]"));
  expect(p.columns).toEqual(["Coffee", "Tea"]);
  expect(
    p.rows.map((r) => [r.key, ...r.cells.map((c) => c.value), r.total.value]),
  ).toEqual([
    ["East", 6, 9, 15],
    ["West", 12, 13.5, 25.5],
  ]);
  expect(p.totals.map((c) => c.value)).toEqual([18, 22.5]);
  expect(p.rows[0].cells[1].ids).toEqual([input.records[0].id]);
  s.edit(input.revision, input.records[0].id, "Amount", 18);
  expect(p.total.value).toBe(40.5);
  expect(p.revision).not.toBe(s.read().revision);
  expect(buildPivot(s.read(), spec).total.value).toBe(49.5);
  expect(
    buildPivot(s.read(), {
      ...spec,
      filter: { field: "Product", equals: "Tea" },
    }).total.value,
  ).toBe(31.5);
  expect(Object.isFrozen(p.total.ids)).toBe(true);
  s.dispose();
});
it("distinguishes blank, number and text keys and counts nonempty values", () => {
  const s = sample([
    [1, "Tea", 0],
    ["1", "Tea", false],
    [undefined, "Coffee", undefined],
    [undefined, "Coffee", "x"],
  ]);
  expect(() => buildPivot(s.read(), spec)).toThrow(/numeric/);
  const p = buildPivot(s.read(), { ...spec, aggregate: "count" });
  expect(p.rows.map((r) => r.key)).toEqual([1, "1", undefined]);
  expect(p.total.value).toBe(3);
  expect(p.rows[0].cells[0].ids).toEqual([]);
  expect(
    buildPivot(s.read(), {
      ...spec,
      filter: { field: "Region", equals: "missing" },
    }).total.value,
  ).toBe(0);
  s.dispose();
});
it("rejects partial, duplicated, unknown or oversized inputs", () => {
  const s = sample(),
    input = s.read();
  expect(() =>
    buildPivot(s.read({ filter: { field: "Product", equals: "Tea" } }), spec),
  ).toThrow(/incomplete/i);
  expect(() =>
    buildPivot(
      { ...input, records: input.records.map(() => input.records[0]) },
      spec,
    ),
  ).toThrow(/record/i);
  expect(() => buildPivot(input, { ...spec, value: "Missing" })).toThrow(
    /field/i,
  );
  expect(() => buildPivot(input, { ...spec, row: "Product" })).toThrow(
    /field/i,
  );
  s.dispose();
  const wide = sample(Array.from({ length: 257 }, (_, i) => [i, i, 1]));
  expect(() => buildPivot(wide.read(), spec)).toThrow(/limit/i);
  wide.dispose();
});
it("uses physical order independently of presentation and captures the definition once", () => {
  const s = sample([
    ["East", "Tea", 1e18],
    ["East", "Tea", -1e18],
    ["East", "Tea", 1],
  ]);
  const first = buildPivot(s.read(), spec);
  expect(
    buildPivot(s.read({ sort: { field: "Amount", descending: true } }), spec),
  ).toEqual(first);
  let reads = 0;
  const report = buildPivot(s.read(), {
    ...spec,
    get aggregate(): "sum" | "count" {
      return ++reads === 1 ? "sum" : "count";
    },
  });
  expect(reads).toBe(1);
  expect(report.definition.aggregate).toBe("sum");
  expect(report.total.value).toBe(1);
  s.dispose();
});

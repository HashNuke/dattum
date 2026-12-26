import { it, expect } from "vitest";
import { salesTable } from "./sales-table";
it("rehearses the Sales table against a fixed data range and rejects header collisions", () => {
  expect(() => salesTable(true)).toThrow(/Duplicate/);
  const m = salesTable();
  const state = m.getSnapshot;
  expect(state()).toMatchObject({ total: 40.5, fixed: 40.5, area: "A1:E5" });
  m.sort();
  m.setFilters([{ field: "Product", op: "equals", value: "Tea" }]);
  expect(state().rows.map((r) => r.row)).toEqual([3, 1]);
  m.edit(state().rows[1].id, 4);
  expect(state().total).toBe(49.5);
  m.append();
  expect(state().rows.at(-1)?.formula).toBe("C6*D6");
  expect(state()).toMatchObject({ total: 54, fixed: 49.5, area: "A1:E6" });
  m.undo();
  expect(state().total).toBe(49.5);
  m.redo();
  expect(state().total).toBe(54);
  m.dispose();
});
it("keeps pivot totals independent of source filters and marks old results stale", () => {
  const m = salesTable(),
    state = m.getSnapshot;
  expect(state().pivot.total.value).toBe(40.5);
  m.setFilters([
    { field: "Product", op: "equals", value: "Tea" },
    { field: "Units", op: "gt", value: 1 },
  ]);
  expect(state().rows).toHaveLength(2);
  expect(state().stale).toBe(false);
  m.edit(state().rows[0].id, 4);
  expect(state().stale).toBe(true);
  expect(state().pivot.total.value).toBe(40.5);
  expect(() => m.drill(state().pivot.total)).toThrow();
  m.refreshPivot();
  expect(state().pivot.total.value).toBe(49.5);
  expect(m.drill(state().pivot.total)).toHaveLength(4);
  m.refreshPivot({
    ...state().pivot.definition,
    filter: { field: "Product", equals: "Tea" },
  });
  expect(state().pivot.total.value).toBe(31.5);
  m.append();
  expect(state().rows).toHaveLength(2);
  m.refreshPivot({ ...state().pivot.definition, filter: undefined });
  expect(state().pivot.total.value).toBe(54);
  expect(() =>
    m.refreshPivot({ ...state().pivot.definition, value: "Region" }),
  ).toThrow();
  expect(state().pivot.total.value).toBe(54);
  m.dispose();
});
it("checks nonempty counts independently", () => {
  const m = salesTable(),
    s = m.getSnapshot;
  m.source.edit(s().revision, s().rows[0].id, "Product", "");
  m.refreshPivot({
    row: "Region",
    column: "Units",
    value: "Product",
    aggregate: "count",
  });
  expect(s().pivot.total.value).toBe(3);
  m.dispose();
});

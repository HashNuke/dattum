import { createDataGrid } from "@dattum/core";
// Compiled by the playground typecheck. No runtime import.
export function checkStrictTypes() {
  const grid = createDataGrid({
    strict: true,
    columns: [
      { field: "sku", title: "SKU", type: "text" },
      { field: "stock", title: "Stock", type: "number" },
      {
        field: "status",
        title: "Status",
        type: "singleSelect",
        options: [{ id: "s", label: "Sent" }],
      },
      { field: "date", title: "Date", type: "date", nullable: true },
    ],
    rows: [{ id: "p", sku: "0012", stock: 4, status: "s", date: null }],
  });
  const n: number = grid.getField({ id: "p", field: "stock" });
  grid.setField({ id: "p", field: "date", value: null });
  grid.setField({ id: "p", field: "stock", value: n });
  // @ts-expect-error numeric fields require canonical numbers
  grid.setField({ id: "p", field: "stock", value: "1" });
  // @ts-expect-error fields are inferred from the columns
  grid.getField({ id: "p", field: "other" });
  // @ts-expect-error nonnullable
  grid.setField({ id: "p", field: "sku", value: null });
  // @ts-expect-error pass option IDs rather than labels
  grid.setField({ id: "p", field: "status", value: "Sent" });
}
export function legacy(
  input: Parameters<typeof createDataGrid>[0],
): ReturnType<typeof createDataGrid> {
  const grid = createDataGrid(input);
  void grid.getState().data.kind;
  return grid;
}
legacy({ columns: [{ field: "x", title: "X" }], rows: [{ id: "s", x: "" }] });
createDataGrid({
  strict: true,
  columns: [{ field: "date", title: "Date", type: "date", nullable: true }],
  rows: [{ id: "p" }],
});
import type { StrictColumn } from "@dattum/core";
const columns = [
  { type: "number", field: "stock", title: "Stock" },
] satisfies StrictColumn[];
createDataGrid({ strict: true, columns, rows: [{ id: "p", stock: 3 }] });
// @ts-expect-error widened field names still require an ID
createDataGrid({ strict: true, columns, rows: [{ stock: 3 }] });
// @ts-expect-error record IDs are strings even with widened field names
createDataGrid({ strict: true, columns, rows: [{ id: false, stock: 3 }] });

import {
  buildPivot,
  createTableSource,
  createWorkbook,
  createSpreadsheet,
  filterRecords,
} from "@dattam/core";

/** Time complete source reads and grouping. Exclude fixture generation and validation. */
export function pivotRun(rows: number, regions: number) {
  const fields = ["Region", "Product", "Amount"];
  function* cells() {
    for (const [column, value] of fields.entries())
      yield { row: 0, column, value };
    for (let i = 0; i < rows; i++) {
      yield {
        row: i + 1,
        column: 0,
        value: "R" + (Math.floor(i / 2) % regions),
      };
      yield { row: i + 1, column: 1, value: i % 2 ? "Coffee" : "Tea" };
      yield { row: i + 1, column: 2, value: 2 };
    }
  }
  const editor = createSpreadsheet({
    workbook: createWorkbook([{ id: "s", name: "Sales", cells: cells() }]),
  });
  editor.defineTable(0, {
    sheetId: "s",
    name: "SalesData",
    columns: 3,
    rows: rows + 1,
    row: 0,
    column: 0,
  });
  const source = createTableSource(editor, "SalesData");
  try {
    const spec = {
      row: "Region",
      column: "Product",
      value: "Amount",
      aggregate: "sum",
    } as const;
    let start = performance.now();
    const input = source.read(),
      full = buildPivot(input, spec);
    const initialMs = performance.now() - start;
    start = performance.now();
    const filtered = filterRecords(input.records, fields, [
      { field: "Product", op: "equals", value: "Tea" },
    ]);
    const filterMs = performance.now() - start;
    const tea = { ...spec, filter: { field: "Product", equals: "Tea" } };
    const before = buildPivot(input, tea);
    source.edit(input.revision, input.records[0].id, "Amount", 3);
    start = performance.now();
    const next = source.read(),
      result = buildPivot(next, tea);
    const refreshMs = performance.now() - start;
    const totals = new Map<string, number>();
    for (const {
      values: [region, product, amount],
    } of next.records) {
      if (product !== "Tea") continue;
      const key = String(region);
      totals.set(key, (totals.get(key) ?? 0) + Number(amount));
    }
    const changed = result.rows.filter(
      (r, i) => r.total.value !== before.rows[i].total.value,
    ).length;
    const groups = full.rows.length * full.columns.length;
    if (
      changed !== 1 ||
      groups !== 2 * regions ||
      full.total.value !== rows * 2 ||
      filtered.length !== rows / 2 ||
      before.total.value !== rows ||
      result.total.value !== rows + 1 ||
      result.rows.length !== totals.size ||
      result.rows.some((r) => r.total.value !== totals.get(String(r.key)))
    )
      throw Error("Pivot check failed");
    return {
      scenario: "pivot.refresh",
      rows,
      regions,
      initialGroups: groups,
      refreshGroups: result.rows.length * result.columns.length,
      filtered: filtered.length,
      changed,
      total: result.total.value,
      initialMs,
      filterMs,
      refreshMs,
    };
  } finally {
    source.dispose();
  }
}

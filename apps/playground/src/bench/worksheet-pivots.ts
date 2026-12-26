import {
  createAuthoredWorkbook,
  createWorkbook,
  createWorkbookPresenter,
  createWorksheetPivot,
  type PivotDefinition,
  type PivotReport,
  type StoredCell,
  type WorksheetPivot,
} from "@dattam/core";

/** Count contributor references independently of engine-specific object sizes. */
function references(report: PivotReport) {
  let count = report.total.ids.length;
  for (const col of report.totals) count += col.ids.length;
  for (const row of report.rows) {
    count += row.total.ids.length;
    for (const cell of row.cells) count += cell.ids.length;
  }
  return count;
}

/** Measure the actual worksheet controller in a disposable worker. Source
 * amounts are calculated rows. Unrelated format patches exercise clipping. */
export function worksheetPivotWorkload(rows: 200 | 50000 | 100000) {
  function* cells(): Generator<StoredCell> {
    for (const [column, value] of [
      "Region",
      "Product",
      "Units",
      "Price",
      "Amount",
    ].entries())
      yield { row: 0, column, value };
    for (let row = 1; row <= rows; row++) {
      yield {
        row,
        column: 0,
        value: "Region " + (Math.floor((row - 1) / 2) % 32),
      };
      yield { row, column: 1, value: row % 2 ? "Coffee" : "Tea" };
      yield { row, column: 2, value: 2 };
      yield { row, column: 3, value: 3 };
      yield {
        row,
        column: 4,
        value: { formula: "C" + (row + 1) + "*D" + (row + 1) },
      };
    }
  }
  const start = performance.now();
  const formats = Array.from({ length: 1024 }, (_, row) => ({
    sheetId: "s",
    column: 6,
    row,
    columns: 1,
    rows: 1,
    code: "0.0%" as const,
  }));
  const { editor, entry } = createAuthoredWorkbook({
    source: "new",
    formulas: true,
    workbook: createWorkbook(
      [{ id: "s", name: "Sales", cells: cells() }],
      1900,
      formats,
    ),
  });
  const p = createWorkbookPresenter(editor, { entry });
  let pivot: WorksheetPivot | undefined;
  try {
    const sum: PivotDefinition = {
      row: "Region",
      column: "Product",
      value: "Amount",
      aggregate: "sum",
    };
    const tea = { ...sum, filter: { field: "Product", equals: "Tea" } };
    const setup = performance.now();
    pivot = createWorksheetPivot(p, { range: "A1:E" + (rows + 1) });
    const bound = performance.now();
    const report = pivot.refresh(sum);
    const aggregated = performance.now();
    const firstPage = pivot.details(report, report.total);
    const ready = performance.now();
    const first = firstPage.records[0].row;
    const ids = references(report);
    if (
      pivot.records !== rows ||
      report.rows.length !== 32 ||
      report.columns.length !== 2 ||
      report.total.value !== rows * 6 ||
      first !== 1 ||
      firstPage.total !== rows ||
      ids !== rows * 4
    )
      throw Error("Wrong initial pivot values");
    const filtering = performance.now();
    const filtered = pivot.refresh(tea);
    const filterMs = performance.now() - filtering;
    if (
      filtered.total.value !== rows * 3 ||
      filtered.total.ids.length !== rows / 2
    )
      throw Error("Incorrect filter");
    const editing = performance.now();
    editor.apply(0, [{ sheetId: "s", row: rows, column: 2, value: 4 }]);
    const edited = performance.now();
    // Batch this very short check to avoid timer quantization.
    let staleChecks = 0;
    for (let i = 0; i < 10000; i++) if (pivot.stale(filtered)) staleChecks++;
    const staleMs = performance.now() - edited;
    let refused = false;
    try {
      pivot.details(filtered, filtered.total);
    } catch {
      refused = true;
    }
    if (!refused || staleChecks !== 10000)
      throw Error("Stale records stayed live");
    const refreshing = performance.now();
    const updated = pivot.refresh(tea);
    const current = performance.now();
    const lastPage = pivot.details(updated, updated.total, rows / 2 - 20);
    const opened = performance.now();
    const last = lastPage.records.at(-1)!;
    lastPage.jump(last);
    const jumpMs = performance.now() - opened;
    if (
      last.row !== rows ||
      p.getSnapshot().selection.row !== rows ||
      last.values[4] !== 12 ||
      updated.total.value !== rows * 3 + 6 ||
      lastPage.total !== rows / 2
    )
      throw Error("Wrong physical contributor");
    const cleanup = performance.now();
    pivot.dispose();
    p.dispose();
    const disposeMs = performance.now() - cleanup;
    const retired = pivot.stale(updated);
    if (!retired) throw Error("Pivot stayed live after disposal");
    return {
      scenario: "worksheet.pivot" as const,
      rows,
      formats: formats.length,
      groups: report.rows.length,
      references: ids,
      total: report.total.value,
      filtered: filtered.total.value,
      refreshed: updated.total.value,
      contributors: lastPage.total,
      first,
      last: last.row,
      staleChecks,
      refused,
      retired,
      setupMs: setup - start,
      bindMs: bound - setup,
      aggregateMs: aggregated - bound,
      firstPageMs: ready - aggregated,
      filterMs,
      editMs: edited - editing,
      staleMs,
      refreshMs: current - refreshing,
      lastPageMs: opened - current,
      jumpMs,
      disposeMs,
    };
  } finally {
    pivot?.dispose();
    p.dispose();
  }
}

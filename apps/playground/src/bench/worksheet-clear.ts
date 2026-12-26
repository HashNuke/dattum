import {
  cellTools,
  createAuthoredWorkbook,
  createWorkbook,
  createWorkbookPresenter,
  createWorksheetMenus,
  readStoredCell,
  storedCells,
} from "@dattam/core";

/** Time the same menu command used by Delete. Exclude fixture creation and result checks. */
export async function clearWorkload(rows: number) {
  const started = performance.now();
  const { editor, entry } = createAuthoredWorkbook({
    source: "new",
    formulas: true,
    workbook: createWorkbook([
      {
        id: "s",
        name: "Sales",
        cells: Array.from({ length: rows }, (_, row) => ({
          row,
          column: 0,
          value: row + 1,
        })),
      },
    ]),
  });
  // Keep the full layout budget live on adjacent columns while shrinking the data bounds.
  editor.applyLayout(
    0,
    Array.from({ length: 256 }, (_, row) => ({
      kind: "merge" as const,
      sheetId: "s",
      row,
      column: 1,
      rows: 1,
      columns: 2,
    })),
  );
  const p = createWorkbookPresenter(editor, { entry });
  const tools = cellTools();
  const menus = createWorksheetMenus(
    p,
    {},
    { bar: [tools.group], commands: tools.commands },
  );
  const clear = () => menus.run("clearContents", "bar");
  const sheet = () => editor.getWorkbook().sheets[0];
  const last = { row: rows - 1, column: 0 };
  try {
    p.selectRow(last.row);
    const ready = performance.now();
    await clear();
    const rowMs = performance.now() - ready;
    if (
      sheet().rows !== rows - 1 ||
      readStoredCell(sheet(), last) !== undefined
    )
      throw Error("Row clear failed to shrink the sheet");
    p.undo();
    if (readStoredCell(sheet(), last) !== rows)
      throw Error("Row clear failed to undo");
    p.selectColumn(0);
    const initial = editor.history().undo;
    const start = performance.now();
    await clear();
    const done = performance.now();
    const steps = editor.history().undo - initial;
    const cleared = editor.history().cells;
    if (
      steps !== 1 ||
      cleared !== rows ||
      sheet().rows !== 0 ||
      sheet().columns !== 0
    )
      throw Error("Column clear failed to commit in one step");
    const undo = performance.now();
    p.undo();
    const restoredAt = performance.now();
    const merges = editor.getWorkbook().layout!.length;
    let restored = 0,
      total = 0;
    for (const { row, column, value } of storedCells(sheet())) {
      if (
        column !== 0 ||
        row !== restored ||
        typeof value !== "number" ||
        value !== row + 1
      )
        throw Error("Unexpected value after undo");
      restored++;
      total += value;
    }
    if (restored !== rows || merges !== 256)
      throw Error("Incomplete column undo");
    return {
      scenario: "worksheet.clear" as const,
      rows,
      merges,
      cleared,
      restored,
      total,
      steps,
      setupMs: ready - started,
      rowMs,
      clearMs: done - start,
      undoMs: restoredAt - undo,
      checkMs: performance.now() - restoredAt,
    };
  } finally {
    menus.dispose();
    p.dispose();
  }
}

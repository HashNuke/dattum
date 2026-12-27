import {
  createAuthoredWorkbook,
  createWorkbook,
  createWorkbookPresenter,
  createWorksheetTables,
  readStoredCell,
  type StoredCell,
} from "@dattum/core";

/** Identical input cells for the memory and file measurements. */
export function tableInput(rows: 200 | 50000 | 100000) {
  function* cells(): Generator<StoredCell> {
    for (const [column, value] of ["Units", "Price", "Amount"].entries())
      yield { row: 0, column, value };
    for (let row = 1; row <= rows; row++) {
      yield { row, column: 0, value: 2 };
      yield { row, column: 1, value: 3 };
    }
  }
  return createWorkbook([{ id: "s", name: "Sales", cells: cells() }]);
}

/** Time a calculated table in a disposable worker. Check one-step creation,
 * immediate undo and redo before a stress-size batch can age out of history. */
export function tableWorkload(rows: 200 | 50000 | 100000) {
  const start = performance.now();
  const { editor, entry } = createAuthoredWorkbook({
    source: "new",
    formulas: true,
    workbook: tableInput(rows),
  });
  const p = createWorkbookPresenter(editor, { entry });
  const tools = createWorksheetTables(p);
  function amount(row: number) {
    const value = p.getSnapshot().calculated!({ sheetId: "s", row, column: 2 });
    if (typeof value !== "number") throw Error("Missing calculated amount");
    return value;
  }
  try {
    const setup = performance.now();
    const plan = tools.review({
      range: "A1:C" + (rows + 1),
      name: "Orders",
      product: { left: "Units", right: "Price" },
    });
    const review = performance.now();
    plan.create();
    const created = performance.now();
    const { undo: createdSteps, cells: historyCells } = editor.history();
    if (createdSteps !== 1 || plan.fill !== rows || historyCells !== rows)
      throw Error("Table creation was not atomic");
    let total = 0;
    for (let row = 1; row <= rows; row++) total += amount(row);
    if (total !== rows * 6) throw Error("Invalid calculated column");
    const verified = performance.now();
    const before = editor.getWorkbook().tables![0];
    p.undo();
    const undo = performance.now();
    const restored =
      tools.names().length === 0 &&
      readStoredCell(editor.getWorkbook().sheets[0], {
        row: rows,
        column: 2,
      }) === undefined;
    if (!restored) throw Error("Incomplete table undo");
    const redoStart = performance.now();
    p.redo();
    const redoMs = performance.now() - redoStart;
    if (editor.getWorkbook().tables?.[0] !== before || amount(rows) !== 6)
      throw Error("Lost table identity on redo");
    const edit = performance.now();
    editor.apply(editor.getChangeRevision(), [
      { sheetId: "s", row: rows, column: 0, value: 4 },
    ]);
    const recalculated = amount(rows);
    const editMs = performance.now() - edit;
    if (recalculated !== 12) throw Error("Recalculation failed");
    p.undo();
    if (amount(rows) !== 6) throw Error("Edit undo failed");
    const inspect = performance.now();
    const table = tools.inspect("Orders");
    const appendStart = performance.now();
    let appended: number | "limit";
    if (rows === 100000) {
      if (!table.blocked?.includes("limits"))
        throw Error("Unprotected table limit");
      const unchanged = editor.getWorkbook();
      let rejected = false;
      try {
        table.append(["2", "5"]);
      } catch {
        rejected = true;
      }
      if (!rejected || editor.getWorkbook() !== unchanged)
        throw Error("Append crossed the table limit");
      appended = "limit";
    } else {
      table.append(["2", "5"]);
      appended = amount(rows + 1);
      if (appended !== 10) throw Error("Wrong appended amount");
    }
    const appendMs = performance.now() - appendStart;
    const cleanup = performance.now();
    tools.dispose();
    p.dispose();
    return {
      scenario: "worksheet.table" as const,
      rows,
      formulas: plan.fill,
      createdSteps,
      historyCells,
      total,
      recalculated,
      appended,
      restored,
      setupMs: setup - start,
      reviewMs: review - setup,
      createMs: created - review,
      checkMs: verified - created,
      undoMs: undo - verified,
      redoMs,
      editMs,
      inspectMs: appendStart - inspect,
      appendMs,
      disposeMs: performance.now() - cleanup,
    };
  } finally {
    tools.dispose();
    p.dispose();
  }
}

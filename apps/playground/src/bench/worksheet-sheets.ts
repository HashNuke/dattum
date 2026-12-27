import {
  createWorkbook,
  createAuthoredWorkbook,
  createWorkbookPresenter,
  createWorksheetMenus,
  sheetCommand,
  createWorksheetChanges,
  address,
} from "@dattum/core";

/** Time sheet creation, history and the same 100 switches with and without
 * the appended sheet. Use identical views and formula observers throughout.
 * Timings exclude fixture setup, result assertions and rendering. */
export async function sheetWorkload(rows: number) {
  const start = performance.now();
  const { editor, sheets, entry } = createAuthoredWorkbook({
    source: "new",
    formulas: true,
    sheets: true,
    workbook: createWorkbook([
      {
        id: "data",
        name: "Sales",
        cells: Array.from({ length: rows }, (_, row) => ({
          row,
          column: 0,
          value: row + 1,
        })),
      },
      {
        id: "summary",
        name: "Summary",
        cells: [{ row: 0, column: 0, value: { formula: "'Sheet 1'!A1+1" } }],
      },
    ]),
  });
  const original = editor.getWorkbook().sheets;
  const p = createWorkbookPresenter(editor, { entry });
  const changes = createWorksheetChanges(editor, p);
  const add = sheetCommand(sheets, p);
  const menus = createWorksheetMenus(
    p,
    {},
    { bar: [{ label: "Insert", items: [add.id] }], commands: [add] },
  );
  const switches = 100,
    formulaResults: ("#REF!" | 1)[] = [];
  function check(revision: number, active: string, expected: "#REF!" | 1) {
    const snapshot = p.getSnapshot(),
      tracked = changes.getSnapshot();
    const result = snapshot.calculated!({
      sheetId: "summary",
      row: 0,
      column: 0,
    });
    const shown =
      typeof result === "object" && result && "error" in result
        ? result.error
        : result;
    if (
      snapshot.revision !== revision ||
      snapshot.sheetId !== active ||
      snapshot.book.sheets.length !== (expected === 1 ? 3 : 2) ||
      original.some((sheet, i) => snapshot.book.sheets[i] !== sheet) ||
      shown !== expected ||
      tracked.count !== 0 ||
      tracked.sheets !== (expected === 1)
    )
      throw Error("Worksheet, selection or formula changed unexpectedly");
    formulaResults.push(expected);
  }
  function navigate() {
    // The final coordinate alone cannot distinguish a real round trip
    // from a no-op. Record each visible transition, then verify off the clock.
    const seen: string[] = [];
    const stop = p.subscribe(() => seen.push(p.getSnapshot().sheetId));
    let elapsed: number;
    try {
      const t = performance.now();
      for (let i = 0; i < switches; i++) p.activate(i % 2 ? "data" : "summary");
      elapsed = performance.now() - t;
    } finally {
      stop();
    }
    if (
      seen.length !== switches ||
      seen.some((id, i) => id !== original[1 - (i % 2)].id)
    )
      throw Error("Expected alternating worksheets");
    const state = p.getSnapshot();
    if (
      state.sheetId !== "data" ||
      state.selection.row !== rows - 1 ||
      state.selection.column !== 0
    )
      throw Error("Lost selection on the last row");
    return elapsed;
  }
  try {
    p.select({ row: rows - 1, column: 0 });
    const setupMs = performance.now() - start;
    check(0, "data", "#REF!");
    const beforeMs = navigate();
    const begin = performance.now();
    await menus.run(add.id, "bar");
    const addMs = performance.now() - begin;
    const added = editor.getWorkbook().sheets[2],
      steps = editor.history().undo;
    if (
      !added ||
      added.name !== "Sheet 1" ||
      steps !== 1 ||
      address(p.getSnapshot().selection) !== "A1"
    )
      throw Error("Expected one blank sheet at A1");
    check(1, added.id, 1);
    const undo = performance.now();
    p.undo();
    const undoMs = performance.now() - undo;
    check(2, "summary", "#REF!");
    const redo = performance.now();
    p.redo();
    const redoMs = performance.now() - redo;
    check(3, added.id, 1);
    const restored = editor.getWorkbook().sheets[2];
    if (restored.id !== added.id || restored.name !== added.name)
      throw Error("Redo changed the worksheet identity");
    p.activate("data");
    const afterMs = navigate();
    return {
      scenario: "worksheet.sheets" as const,
      rows,
      revision: editor.getChangeRevision(),
      sheets: editor.getWorkbook().sheets.length,
      steps,
      switches,
      selected: address(p.getSnapshot().selection),
      added: added.name,
      formulaResults,
      setupMs,
      beforeMs,
      addMs,
      undoMs,
      redoMs,
      afterMs,
    };
  } finally {
    menus.dispose();
    changes.dispose();
    p.dispose();
  }
}

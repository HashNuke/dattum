import {
  createAuthoredWorkbook,
  createCalculation,
  createWorkbook,
  readStoredCell,
  type StoredCell,
} from "@dattam/core";

/** Time a two-row insertion, its history and an edit inside the expanded SUM.
 * Setup, initial calculation and correctness checks stay outside each sample. */
export function insertPairWorkload(rows: 200 | 50000 | 100000) {
  function* cells(): Generator<StoredCell> {
    for (let row = 0; row < rows; row++)
      yield { row, column: 0, value: row + 1 };
    yield {
      row: rows - 1,
      column: 1,
      value: { formula: "SUM(A1:A" + rows + ")" },
    };
  }
  const { editor } = createAuthoredWorkbook({
    source: "new",
    formulas: true,
    workbook: createWorkbook([
      { id: "Sales", name: "Sales", cells: cells() },
      {
        id: "Summary",
        name: "Summary",
        cells: [{ row: 0, column: 0, value: { formula: "Sales!$B$" + rows } }],
      },
    ]),
  });
  const calculation = createCalculation(editor);
  const expected = (rows * (rows + 1)) / 2;
  function check(last: number, expectedTotal: number) {
    const { sheets } = editor.getWorkbook();
    const owner = readStoredCell(sheets[0], { row: last - 1, column: 1 });
    const total = calculation.read({ sheetId: "Summary", row: 0, column: 0 });
    if (
      !owner ||
      typeof owner !== "object" ||
      !("formula" in owner) ||
      owner.formula !== "SUM(A1:A" + last + ")" ||
      total !== expectedTotal
    )
      throw Error("Unexpected SUM or cross-sheet result");
    return total;
  }
  try {
    check(rows, expected);
    let start = performance.now();
    const preview = editor.previewReferences({
      kind: "insert",
      axis: "row",
      sheetId: "Sales",
      before: 1,
      count: 2,
      revision: 0,
    });
    const previewMs = performance.now() - start;
    if (preview.moved !== rows || preview.formulas.length !== 2)
      throw Error("Incomplete insertion preview");
    start = performance.now();
    editor.commitReferences(preview.token);
    const commitMs = performance.now() - start;
    const steps = editor.getWorkbook().revision;
    const total = check(rows + 2, expected);
    start = performance.now();
    editor.undo();
    const undoMs = performance.now() - start;
    const restored = check(rows, expected);
    start = performance.now();
    editor.redo();
    const redoMs = performance.now() - start;
    check(rows + 2, expected);
    start = performance.now();
    editor.apply(editor.getWorkbook().revision, [
      { sheetId: "Sales", row: 1, column: 0, value: 7 },
    ]);
    const editMs = performance.now() - start;
    const recalculated = check(rows + 2, expected + 7);
    return {
      scenario: "worksheet.insert",
      rows,
      moved: preview.moved,
      formulas: preview.formulas.length,
      steps,
      total,
      restored,
      recalculated,
      previewMs,
      commitMs,
      undoMs,
      redoMs,
      editMs,
    };
  } finally {
    calculation.dispose();
  }
}

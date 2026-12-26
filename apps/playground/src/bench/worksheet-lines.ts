import {
  createAuthoredWorkbook,
  createWorkbookPresenter,
  reviewDeletion,
  createWorkbook,
  readStoredCell,
  type StoredCell,
} from "@dattam/core";

type Rows = 200 | 50000 | 100000;

/** Insert a pair of rows in a local SUM and check an absolute reference from Summary. */
export function insertPairWorkload(rows: Rows) {
  return measure(rows, false);
}

/** Remove values 2 and 3. Confirm the review and check the same dependent formula. */
export function deletePairWorkload(rows: Rows) {
  return measure(rows, true);
}

// Both operations use the same fixture and one authored presenter. Keep
// setup, selection, initial calculation and checks out of the samples.
function measure(rows: Rows, remove: boolean) {
  function* cells(): Generator<StoredCell> {
    for (let row = 0; row < rows; row++)
      yield { row, column: 0, value: row + 1 };
    yield {
      row: rows - 1,
      column: 1,
      value: { formula: "SUM(A1:A" + rows + ")" },
    };
  }
  const { editor, entry } = createAuthoredWorkbook({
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
  const presenter = createWorkbookPresenter(editor, { entry });
  presenter.selectRow(1);
  presenter.selectRow(2, true);
  const expected = (rows * (rows + 1)) / 2;
  function check(last: number, expectedTotal: number) {
    const { sheets } = editor.getWorkbook();
    const owner = readStoredCell(sheets[0], { row: last - 1, column: 1 });
    const total = presenter.getSnapshot().calculated!({
      sheetId: "Summary",
      row: 0,
      column: 0,
    });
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
  function review() {
    if (remove) {
      const result = reviewDeletion(presenter, "row");
      const { moved, removed, rewrittenFormulas: formulas } = result.summary;
      return { moved, removed, formulas, commit: () => result.commit(true) };
    }
    const preview = editor.previewReferences({
      kind: "insert",
      axis: "row",
      sheetId: "Sales",
      before: 1,
      count: 2,
      revision: 0,
    });
    return {
      moved: preview.moved,
      removed: 0,
      formulas: preview.formulas.length,
      commit: () => editor.commitReferences(preview.token),
    };
  }
  try {
    check(rows, expected);
    const last = rows + (remove ? -2 : 2);
    const next = expected - (remove ? 5 : 0);
    let start = performance.now();
    const { moved, removed, formulas, commit } = review();
    const previewMs = performance.now() - start;
    if (
      moved !== (remove ? rows - 2 : rows) ||
      removed !== (remove ? 2 : 0) ||
      formulas !== 2
    )
      throw Error("Incomplete structural review");
    start = performance.now();
    commit();
    const commitMs = performance.now() - start;
    const steps = editor.getWorkbook().revision;
    const total = check(last, next);
    start = performance.now();
    editor.undo();
    const undoMs = performance.now() - start;
    const restored = check(rows, expected);
    start = performance.now();
    editor.redo();
    const redoMs = performance.now() - start;
    check(last, next);
    start = performance.now();
    editor.apply(editor.getWorkbook().revision, [
      { sheetId: "Sales", row: 1, column: 0, value: remove ? 11 : 7 },
    ]);
    const editMs = performance.now() - start;
    const recalculated = check(last, next + 7);
    return {
      scenario: remove ? "worksheet.delete" : "worksheet.insert",
      rows,
      moved,
      removed,
      formulas,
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
    presenter.dispose();
  }
}

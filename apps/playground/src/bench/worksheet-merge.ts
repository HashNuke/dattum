import {
  createAuthoredWorkbook,
  createWorkbook,
  createWorkbookPresenter,
  storedCells,
  reviewMerge,
} from "@dattam/core";

const side = 256;
const lost = side * side - 1;
function fixture(rows: number) {
  const cells = Array.from({ length: rows }, (_, row) => ({
    row,
    column: 0,
    value: row + 1,
  }));
  for (let row = rows - side; row < rows; row++)
    for (let column = 1; column < side; column++)
      cells.push({ row, column, value: column * rows + row + 1 });
  return createWorkbook([{ id: "s", name: "Sales", cells }]);
}

/** Time a filled 256 by 256 merge at the used edge. Exclude fixture
 * construction, inspection and user wait time from each measured phase. */
export function mergeWorkload(rows: number) {
  if (!Number.isInteger(rows) || rows < side || rows > 100000)
    throw Error("Choose 256 to 100000 rows.");
  const start = performance.now();
  const { editor, entry } = createAuthoredWorkbook({
    source: "new",
    formulas: true,
    workbook: fixture(rows),
  });
  const presenter = createWorkbookPresenter(editor, { entry });
  const first = rows - side;
  const check = (merged: boolean, revision: number) => {
    const book = editor.getWorkbook();
    const area = book.layout?.[0];
    if (
      book.revision !== revision ||
      (merged
        ? book.layout?.length !== 1 ||
          area?.kind !== "merge" ||
          area.sheetId !== "s" ||
          area.row !== first ||
          area.column !== 0 ||
          area.rows !== side ||
          area.columns !== side
        : !!book.layout?.length)
    )
      throw Error("Merge history changed layout incorrectly");
    // Unique stored coordinates and the exact population count prove the
    // rectangle and its entire untouched prefix survived each transition.
    let count = 0;
    for (const { row, column, value } of storedCells(book.sheets[0])) {
      if (
        value !== column * rows + row + 1 ||
        row >= rows ||
        column >= side ||
        (column > 0 && row < first) ||
        (merged && (column > 0 || row > first))
      )
        throw Error("Unexpected value in merge history");
      count++;
    }
    if (count !== first + 1 + (merged ? 0 : lost))
      throw Error("Incomplete merge history");
    return count;
  };
  try {
    presenter.select({ row: first, column: 0 });
    presenter.extend({ row: rows - 1, column: side - 1 });
    const ready = performance.now();
    const review = reviewMerge(presenter);
    const reviewed = performance.now();
    const { range, removed } = review.summary;
    if (removed !== lost) throw Error("Wrong count in merge confirmation");
    const apply = performance.now();
    review.commit(true);
    const applied = performance.now();
    const steps = editor.history().undo;
    if (steps !== 1) throw Error("Merge needs one undo step");
    const retained = check(true, 1);
    const undo = performance.now();
    presenter.undo();
    const undone = performance.now();
    const restored = check(false, 2) - retained;
    const redo = performance.now();
    presenter.redo();
    const redone = performance.now();
    check(true, 3);
    return {
      scenario: "worksheet.merge" as const,
      rows,
      range,
      removed,
      steps,
      retained,
      restored,
      revision: editor.getWorkbook().revision,
      setupMs: ready - start,
      reviewMs: reviewed - ready,
      commitMs: applied - apply,
      undoMs: undone - undo,
      redoMs: redone - redo,
      checkMs:
        apply -
        reviewed +
        (undo - applied) +
        (redo - undone) +
        (performance.now() - redone),
    };
  } finally {
    presenter.dispose();
  }
}

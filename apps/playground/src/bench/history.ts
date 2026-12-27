import {
  createWorkbook,
  createSpreadsheet,
  previewPaste,
  readStoredCell,
} from "@dattum/core";

/** One fresh replay. Fixture generation and correctness checks stay outside timed regions. */
export function historyPaste(rows: 100 | 1000) {
  const editor = createSpreadsheet({
    workbook: createWorkbook([{ id: "s", name: "Inventory" }]),
  });
  let notifications = 0,
    checked = 0;
  const stop = editor.subscribe(() => notifications++);
  const text = Array.from({ length: rows }, (_, i) =>
    Array.from({ length: 10 }, (_, j) => String(i * 10 + j)).join("\t"),
  ).join("\n");
  function check(revision: number) {
    const book = editor.getWorkbook();
    if (book.revision !== revision || notifications !== revision)
      throw Error("Wrong publication count");
    for (let row = 0; row < rows; row++)
      for (let column = 0; column < 10; column++) {
        const actual = readStoredCell(book.sheets[0], { row, column });
        if (actual !== (revision === 2 ? undefined : String(row * 10 + column)))
          throw Error("Incorrect history value");
        checked++;
      }
  }
  const anchor = { row: 0, column: 0 };
  let start = performance.now();
  const p = previewPaste(editor, {
    anchor,
    extent: anchor,
    text,
    sheetId: "s",
    transactionId: "sample",
  });
  const preview = performance.now() - start;
  if (!p.ok) throw Error(p.error.message);
  start = performance.now();
  editor.commit(p.previewId);
  const commit = performance.now() - start;
  check(1);
  start = performance.now();
  editor.undo();
  const undo = performance.now() - start;
  check(2);
  start = performance.now();
  editor.redo();
  const redo = performance.now() - start;
  check(3);
  stop();
  const history = editor.history();
  if (history.undo !== 1 || history.redo !== 0 || history.cells !== rows * 10)
    throw Error("Wrong retained batch");
  return {
    scenario: "history.paste",
    version: 1,
    rows,
    columns: 10,
    timings: { preview, commit, undo, redo },
    notifications,
    checked,
    history,
  };
}

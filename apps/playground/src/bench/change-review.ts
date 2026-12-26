import {
  createWorkbook,
  createWorkbookEditor,
  createWorkbookPresenter,
  createWorksheetChanges,
  readStoredCell,
} from "@dattam/core";

/** Time a dense edit, repeated styling and bounded inspection in a worker.
 * Both paths reuse the same immutable input and writes. Compare repeated runs
 * of each path separately because collection and warmup can affect either one.
 */
export function reviewWorkload(rows: number) {
  const started = performance.now();
  const styleRanges = 512,
    styles = 20,
    reads = 20;
  const writes = Array.from({ length: rows }, (_, row) => ({
    sheetId: "sales",
    row,
    column: 0,
    value: row + 2,
  }));
  const workbook = createWorkbook(
    [
      {
        id: "sales",
        name: "Sales",
        cells: writes.map((cell) => ({ ...cell, value: cell.value - 1 })),
      },
      { id: "other", name: "Inventory" },
    ],
    1900,
    Array.from({ length: styleRanges }, (_, row) => ({
      sheetId: "sales",
      row,
      column: 1,
      rows: 1,
      columns: 1,
      code: "0.0%",
    })),
  );
  const setupMs = performance.now() - started;
  function run(tracking: boolean) {
    const editor = createWorkbookEditor(workbook);
    const p = createWorkbookPresenter(editor);
    const c = tracking ? createWorksheetChanges(editor, p) : undefined;
    try {
      let start = performance.now();
      let revision = editor.apply(0, writes);
      const commitMs = performance.now() - start;
      const sheet = editor.getWorkbook().sheets[0];
      if (
        revision !== 1 ||
        writes.some((w) => readStoredCell(sheet, w) !== w.value)
      )
        throw Error("Unexpected stored values");
      start = performance.now();
      for (let i = 0; i < styles; i++)
        revision = editor.applyFormats(revision, [
          {
            sheetId: "sales",
            row: 0,
            column: 1,
            rows: 1,
            columns: 1,
            code: i % 2 ? "0.00%" : "0%",
          },
        ]);
      const styleMs = performance.now() - start;
      if (
        revision !== styles + 1 ||
        editor.getWorkbook().formats?.length !== styleRanges
      )
        throw Error("Unexpected style batch");
      if (!c) return { commitMs, styleMs };
      editor.apply(revision, [
        { sheetId: "other", row: rows - 1, column: 25, value: 4 },
      ]);
      const snap = c.getSnapshot(),
        changed = snap.count;
      if (
        changed !== rows + 1 ||
        c.sheetCount("sales") !== rows ||
        !snap.formatting
      )
        throw Error("Incorrect changed cells");
      let details = 0;
      start = performance.now();
      for (let i = 0; i < reads; i++) {
        const entries = c.list("sales");
        details = entries.length;
        if (
          details !== 100 ||
          entries[99].previous !== "100" ||
          entries[99].current !== "101"
        )
          throw Error("Unexpected change detail");
      }
      const readMs = performance.now() - start;
      start = performance.now();
      const [detail] = c.list("other");
      const jumped = c.jump(detail);
      const jumpMs = performance.now() - start;
      const found = detail.address;
      if (
        !jumped ||
        found !== "Z" + rows ||
        p.getSnapshot().sheetId !== "other" ||
        p.getSnapshot().selection.row !== rows - 1
      )
        throw Error("Cannot find the independent worksheet edit");
      start = performance.now();
      const accepted = c.accept(snap);
      const acceptMs = performance.now() - start;
      if (!accepted || c.getSnapshot().dirty) throw Error("Baseline failed");
      editor.undo();
      const afterUndo = c.getSnapshot().count;
      editor.redo();
      const afterRedo = c.getSnapshot().count;
      if (afterUndo !== 1 || afterRedo !== 0 || c.getSnapshot().dirty)
        throw Error("Invalid comparison after history");
      return {
        commitMs,
        styleMs,
        review: {
          changed,
          details,
          found,
          readMs,
          jumpMs,
          acceptMs,
          afterUndo,
          afterRedo,
        },
      };
    } finally {
      c?.dispose();
      p.dispose();
    }
  }
  const plain = run(false),
    tracked = run(true);
  if (!tracked.review) throw Error("Missing review");
  return {
    scenario: "worksheet.changes" as const,
    version: 1,
    rows,
    styles,
    styleRanges,
    reads,
    setupMs,
    plainMs: plain.commitMs,
    trackedMs: tracked.commitMs,
    plainStyleMs: plain.styleMs,
    trackedStyleMs: tracked.styleMs,
    ...tracked.review,
  };
}

import {
  createAuthoredWorkbook,
  createWorkbook,
  createWorkbookPresenter,
  createWorksheetList,
  readStoredCell,
  type StoredCell,
  type FilterView,
} from "@dattum/core";

/** Time the same three-column list and a 25-row copy at both sizes. Generate a
 * reverse numeric key so source rows and sorted positions cannot coincide. */
export function listWorkload(rows: 200 | 50000 | 100000) {
  function* cells(): Generator<StoredCell> {
    for (const [column, value] of ["Item", "Stock", "Rank"].entries())
      yield { row: 0, column, value };
    for (let i = 0; i < rows; i++) {
      yield { row: i + 1, column: 0, value: i % 2 ? "Coffee" : "Tea" };
      yield { row: i + 1, column: 1, value: i % 4 };
      yield { row: i + 1, column: 2, value: rows - i };
    }
  }
  const start = performance.now();
  const { editor, entry } = createAuthoredWorkbook({
    source: "new",
    formulas: true,
    workbook: createWorkbook([{ id: "s", name: "Inventory", cells: cells() }]),
  });
  const p = createWorkbookPresenter(editor, { entry });
  const setup = performance.now();
  let view: FilterView | undefined;
  try {
    view = createWorksheetList(p, { range: "A1:C" + (rows + 1), header: true });
    const open = performance.now();
    view.sort("Rank");
    const sort = performance.now();
    view.filter({ field: "Item", op: "contains", value: "tea" });
    view.filter({ field: "Stock", op: "gt", value: 0 });
    const filter = performance.now();
    const matches = view.getSnapshot().rows.length;
    const firstId = view.getSnapshot().rows[0].id;
    if (matches !== rows / 4 || firstId !== String(rows))
      throw Error("Wrong filtered source");
    view.select({ row: 0, column: 0 });
    view.select({ row: 24, column: 2 }, true);
    const copyStart = performance.now();
    const copied = view.copy();
    const copyMs = performance.now() - copyStart;
    const expected = Array.from(
      { length: 25 },
      (_, i) => "Tea\t2\t" + (2 + 4 * i),
    ).join("\r\n");
    if (copied !== expected) throw Error("Wrong visible copy");
    view.select({ row: 0, column: 1 });
    const editStart = performance.now();
    view.begin();
    view.commit("0");
    const editMs = performance.now() - editStart;
    const afterEdit = view.getSnapshot().rows.length;
    const value = () =>
      readStoredCell(editor.getWorkbook().sheets[0], {
        row: rows - 1,
        column: 1,
      });
    if (value() !== 0 || afterEdit !== matches - 1)
      throw Error("Wrong source row edited");
    const undoStart = performance.now();
    p.undo();
    const undoMs = performance.now() - undoStart;
    const restored = view.getSnapshot().rows.length;
    if (value() !== 2 || restored !== matches)
      throw Error("Undo did not restore the source");
    const other = performance.now();
    editor.apply(editor.getChangeRevision(), [
      { sheetId: "s", row: 1, column: 7, value: "Other" },
    ]);
    const unrelatedMs = performance.now() - other;
    if (
      view.getSnapshot().rows.length !== matches ||
      view.getSnapshot().rows[0].id !== firstId
    )
      throw Error("Unrelated edit changed order");
    const cleanup = performance.now();
    view.dispose();
    p.dispose();
    const disposeMs = performance.now() - cleanup;
    const closed = view.getSnapshot().status === "disposed";
    if (!closed) throw Error("List still active");
    return {
      scenario: "worksheet.list" as const,
      rows,
      matches,
      firstId,
      copiedCells: 75,
      afterEdit,
      restored,
      closed,
      setupMs: setup - start,
      openMs: open - setup,
      sortMs: sort - open,
      filterMs: filter - sort,
      copyMs,
      editMs,
      undoMs,
      unrelatedMs,
      disposeMs,
    };
  } finally {
    view?.dispose();
    p.dispose();
  }
}

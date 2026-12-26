import { expect, it } from "vitest";
import {
  createAuthoredWorkbook,
  createWorkbook,
  createWorkbookPresenter,
  readStoredCell,
  reviewDeletion,
  type StoredCell,
} from "./src/index.js";

it("permits 500,000 unique deletion writes with an undo warning and refuses one more before confirmation", () => {
  function* cells(): Generator<StoredCell> {
    for (let i = 0; i < 250000; i++)
      yield { row: i + 250002, column: 0, value: i };
    // The moved destinations occupy rows 1..250000. This extra cell in
    // row 250001 only needs clearing, taking the batch one over the limit.
    yield { row: 250001, column: 0, value: -1 };
  }
  const { editor, entry } = createAuthoredWorkbook({
    source: "new",
    workbook: createWorkbook([{ id: "s", name: "Sales", cells: cells() }]),
  });
  const p = createWorkbookPresenter(editor, { entry });
  const read = (row: number) =>
    readStoredCell(editor.getWorkbook().sheets[0], { row, column: 0 });
  p.selectRow(1);
  p.selectRow(250001, true);
  expect(() => reviewDeletion(p, "row")).toThrow(/500000/);
  expect(editor.getChangeRevision()).toBe(0);
  expect(read(250001)).toBe(-1);
  editor.apply(0, [{ sheetId: "s", row: 250001, column: 0, value: undefined }]);
  const review = reviewDeletion(p, "row");
  expect(review.summary).toMatchObject({
    changed: true,
    mayExpireUndo: true,
    moved: 250000,
    removed: 0,
  });
  expect(review.commit(true)).toBe(2);
  expect(editor.history()).toEqual({ undo: 1, redo: 0, cells: 500000 });
  expect(read(1)).toBe(0);
  expect(read(250000)).toBe(249999);
  expect(read(500001)).toBeUndefined();
  expect(editor.undo()).toBe(true);
  expect(read(1)).toBeUndefined();
  expect(read(500001)).toBe(249999);
  p.dispose();
}, 60000);

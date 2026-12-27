import { expect, it } from "vitest";
import {
  createWorkbookPresenter,
  createWorksheetChanges,
} from "./src/index.js";
import { visibilitySession } from "./visibility-session.js";

const at = { sheetId: "b", row: 0, column: 1 };
const hidden = { sheetId: "c", row: 1, column: 1 };

it("updates hidden cell counts and withheld markers before a review subscriber sees the change", () => {
  const { editor, visibility: v } = visibilitySession();
  const p = createWorkbookPresenter(editor);
  const review = createWorksheetChanges(editor, p);
  const samples: unknown[] = [];
  review.subscribe(() => {
    const { revision, count, hiddenCells, visibility } = review.getSnapshot();
    samples.push([
      revision,
      count,
      hiddenCells,
      visibility,
      review.sheetCount("b"),
      review.hasCell(at),
      review.list("b").length,
    ]);
  });
  try {
    editor.apply(0, [
      { ...at, value: 9 },
      { ...hidden, value: "hidden" },
    ]);
    const entry = review.list("b")[0];
    const before = review.getSnapshot();
    v.hide!(1, "b");
    expect(review.jump(entry)).toBe(false);
    expect(review.accept(before)).toBe(false);
    v.show(2, "c");
    expect(review.list("c")[0].current).toContain("hidden");
    expect(review.hasCell(hidden)).toBe(true);
    editor.undo();
    editor.undo();
    expect(review.jump(entry)).toBe(false);
    expect(review.jump(review.list("b")[0])).toBe(true);
    editor.redo();
    expect(samples).toEqual([
      [1, 2, 1, false, 1, true, 1],
      [2, 2, 2, true, 0, false, 0],
      [3, 2, 1, true, 0, false, 0],
      [4, 2, 2, true, 0, false, 0],
      [5, 2, 1, false, 1, true, 1],
      [6, 2, 2, true, 0, false, 0],
    ]);
    expect(review.accept(review.getSnapshot())).toBe(true);
    expect(review.getSnapshot()).toMatchObject({
      dirty: false,
      visibility: false,
      count: 0,
      hiddenCells: 0,
    });
    editor.undo();
    expect(review.getSnapshot()).toMatchObject({
      dirty: true,
      visibility: true,
      count: 0,
      hiddenCells: 0,
    });
  } finally {
    review.dispose();
    p.dispose();
  }
});

it("consumes queued transitions in order when an earlier subscriber immediately reverses a hide", () => {
  const { editor, visibility: v } = visibilitySession();
  const p = createWorkbookPresenter(editor);
  editor.subscribeChanges((event) => {
    if (event.revision === 2) editor.undo();
  });
  const review = createWorksheetChanges(editor, p);
  const seen: number[] = [];
  const stop = editor.subscribeChanges(() =>
    seen.push(review.getSnapshot().hiddenCells),
  );
  try {
    editor.apply(0, [{ ...at, value: 1 }]);
    v.hide!(1, "b");
    expect(seen).toEqual([0, 1, 0]);
    expect(review.getSnapshot()).toMatchObject({
      revision: 3,
      count: 1,
      hiddenCells: 0,
      visibility: false,
    });
    expect(review.hasCell(at)).toBe(true);
  } finally {
    stop();
    review.dispose();
    p.dispose();
  }
});

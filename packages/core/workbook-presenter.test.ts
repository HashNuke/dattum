import { it, expect } from "vitest";
import {
  createWorkbook,
  createSpreadsheet,
  createWorkbookPresenter,
} from "./src/index.js";

it("keeps typed drafts through validation, follows per-sheet selections and reports stale caches", () => {
  const editor = createSpreadsheet({
    workbook: createWorkbook([
      {
        id: "a",
        name: "A",
        cells: [
          { row: 0, column: 1, value: 2 },
          { row: 1, column: 1, value: { formula: "B1+1", cached: 3 } },
        ],
      },
      { id: "b", name: "B" },
    ]),
  });
  const view = createWorkbookPresenter(editor);
  view.select({ row: 0, column: 1 });
  view.draft("abc");
  expect(view.commit()).toBe(false);
  expect(view.getSnapshot()).toMatchObject({
    draft: "abc",
    error: expect.any(String),
    revision: 0,
  });
  view.draft("8");
  expect(view.commit()).toBe(true);
  view.activate("b");
  view.select({ row: 4, column: 1 });
  view.activate("a");
  expect(view.getSnapshot()).toMatchObject({
    draft: "8",
    revision: 1,
    canUndo: true,
    selection: { row: 0, column: 1 },
  });
  view.select({ row: 1, column: 1 });
  expect(view.getSnapshot()).toMatchObject({
    readOnly: true,
    cacheStatus: "stale",
  });
  view.undo();
  view.select({ row: 0, column: 1 });
  expect(view.getSnapshot().draft).toBe("2");
  view.activate("b");
  expect(view.getSnapshot().selection.row).toBe(4);
  view.dispose();
});
it("does not retarget a pending draft across an intervening write", () => {
  const editor = createSpreadsheet({
    workbook: createWorkbook([{ id: "a", name: "A" }]),
  });
  const view = createWorkbookPresenter(editor);
  view.draft("old");
  editor.apply(0, [{ sheetId: "a", row: 0, column: 0, value: "new" }]);
  expect(view.commit()).toBe(false);
  view.cancel();
  expect(view.getSnapshot().draft).toBe("new");
  view.dispose();
});
it("preserves drafts on reselection and rejects actions after disposal", () => {
  const editor = createSpreadsheet({
    workbook: createWorkbook([{ id: "s", name: "Sales" }]),
  });
  const view = createWorkbookPresenter(editor);
  view.draft("new");
  view.select({ row: 0, column: 0 });
  view.activate("s");
  expect(view.getSnapshot().draft).toBe("new");
  view.dispose();
  expect(() => view.commit()).toThrow();
  expect(() => view.subscribe(() => {})).toThrow();
  expect(editor.getWorkbook().revision).toBe(0);
});

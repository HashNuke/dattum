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
it("preserves reversed selection on rejection, cancellation, stale previews and history", () => {
  const editor = createSpreadsheet({
    workbook: createWorkbook([{ id: "a", name: "Inventory" }]),
  });
  const view = createWorkbookPresenter(editor);
  const anchor = { row: 2, column: 2 },
    extent = { row: 1, column: 1 };
  view.select(anchor);
  view.extend(extent);
  const range = { row: 1, column: 1, rows: 2, columns: 2 };
  expect(view.getSnapshot()).toMatchObject({
    selection: anchor,
    extent,
    range,
  });
  expect(view.previewPaste("bad")).toBe(false);
  expect(view.getSnapshot()).toMatchObject({
    range,
    error: expect.any(String),
    revision: 0,
  });
  const text = "1\t2\n3\t4";
  expect(view.previewPaste(text)).toBe(true);
  expect(view.getSnapshot().paste).toHaveLength(4);
  view.cancel();
  expect(view.confirmPaste()).toBe(false);
  expect(view.getSnapshot()).toMatchObject({ range, revision: 0 });
  view.previewPaste(text);
  editor.apply(0, [{ sheetId: "a", row: 0, column: 0, value: "x" }]);
  expect(view.confirmPaste()).toBe(false);
  expect(view.getSnapshot().error).toMatch(/Stale/);
  expect(view.previewPaste(text)).toBe(true);
  expect(view.confirmPaste()).toBe(true);
  expect(view.getSnapshot()).toMatchObject({ range, revision: 2, draft: "4" });
  view.undo();
  expect(view.getSnapshot().canRedo).toBe(true);
  view.redo();
  expect(view.getSnapshot()).toMatchObject({ range, revision: 4, draft: "4" });
  view.select(anchor);
  expect(view.getSnapshot().range.rows).toBe(1);
  view.draft("pending");
  expect(view.previewPaste("x")).toBe(false);
  expect(view.getSnapshot().draft).toBe("pending");
  view.cancel();
  view.previewPaste("x");
  view.dispose();
  expect(() => view.confirmPaste()).toThrow();
});
it("restores both range endpoints per sheet", () => {
  const editor = createSpreadsheet({
    workbook: createWorkbook([
      { id: "a", name: "A" },
      { id: "b", name: "B" },
    ]),
  });
  const view = createWorkbookPresenter(editor);
  view.select({ row: 2, column: 2 });
  view.extend({ row: 1, column: 1 });
  view.activate("b");
  expect(view.getSnapshot().range.rows).toBe(1);
  view.activate("a");
  expect(view.getSnapshot().range).toEqual({
    row: 1,
    column: 1,
    rows: 2,
    columns: 2,
  });
  view.dispose();
});
it("projects range highlighting, actions and keyboard motion within an editable window", () => {
  const view = createWorkbookPresenter(
    createSpreadsheet({ workbook: createWorkbook([{ id: "s", name: "S" }]) }),
  );
  view.move(1, 1, false);
  view.move(1, 1, true);
  const projected = view.project(4, 4);
  expect(
    projected.rows.flatMap((r) => r.cells).filter((c) => c.selected),
  ).toHaveLength(4);
  expect(projected.rows[2].cells[2].active).toBe(true);
  expect(projected.label).toBe("B2:C3");
  view.previewPaste("a\tb\nc\td");
  view.move(1, 1, false);
  expect(view.project(4, 4).label).toBe("B2:C3");
  view.cancel();
  view.move(-3, -3, false);
  expect(view.project(4, 4).label).toBe("A1");
  view.dispose();
});

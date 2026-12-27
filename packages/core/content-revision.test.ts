import { expect, it } from "vitest";
import {
  createWorkbook,
  createWorkbookEditor,
  createWorkbookPresenter,
  projectWorksheet,
  type Workbook,
} from "./src/index.js";

const at = { row: 0, column: 0 };
const initial = createWorkbook([
  {
    id: "orders",
    name: "Orders",
    cells: [
      { ...at, value: { formula: "B1+1", cached: 3 } },
      { row: 0, column: 1, value: 2 },
    ],
  },
  { id: "rates", name: "Rates", visibility: "hidden" },
]);

function projected(book: Workbook) {
  return projectWorksheet(book, "orders", at, { ...at, rows: 1, columns: 1 })
    .rows[0].cells[0].text;
}

it("restores a visibility-only revision without invalidating an unverified result", () => {
  const snapshot = { ...initial, revision: 2, contentRevision: 0 };
  for (const copy of [
    structuredClone(snapshot),
    JSON.parse(JSON.stringify(snapshot)),
  ]) {
    const editor = createWorkbookEditor(copy);
    const view = createWorkbookPresenter(editor);
    try {
      copy.contentRevision = 1;
      expect(view.getSnapshot()).toMatchObject({
        revision: 2,
        cacheStatus: "unverified",
        book: { contentRevision: 0 },
      });
      expect(projected(editor.getWorkbook())).toBe("3");
      expect(editor.getChangeRevision()).toBe(2);
      expect(() => editor.apply(0, [])).toThrow(/stale/i);
      editor.apply(2, [{ sheetId: "orders", row: 0, column: 1, value: 8 }]);
      expect(editor.getWorkbook().revision).toBe(3);
      expect(editor.getWorkbook()).not.toHaveProperty("contentRevision");
      expect(view.getSnapshot().cacheStatus).toBe("stale");
      expect(projected(editor.getWorkbook())).toBe("Stale");
      expect(editor.undo()).toBe(true);
      expect(editor.getWorkbook().revision).toBe(4);
      expect(editor.getWorkbook()).not.toHaveProperty("contentRevision");
      expect(view.getSnapshot().cacheStatus).toBe("stale");
      expect(editor.redo()).toBe(true);
      expect(editor.getWorkbook().revision).toBe(5);
      expect(editor.getWorkbook()).not.toHaveProperty("contentRevision");
    } finally {
      view.dispose();
    }
  }
});

it("retains old snapshot shapes and normalizes equal content and document revisions", () => {
  for (const input of [
    { ...initial, revision: 1 },
    { ...initial, revision: 1, contentRevision: 1 },
  ]) {
    const editor = createWorkbookEditor(input);
    expect(editor.getWorkbook()).not.toHaveProperty("contentRevision");
    expect(projected(editor.getWorkbook())).toBe("Stale");
    editor.apply(1, [{ sheetId: "orders", row: 1, column: 0, value: 1 }]);
    expect(editor.getWorkbook()).not.toHaveProperty("contentRevision");
  }
});

it("reads each revision once and rejects invalid restored content revisions", () => {
  let reads = 0;
  const editor = createWorkbookEditor({
    ...initial,
    revision: 1,
    get contentRevision() {
      return reads++ === 0 ? 0 : 1;
    },
  });
  expect(editor.getWorkbook().contentRevision).toBe(0);
  expect(reads).toBe(1);
  for (const contentRevision of [
    -1,
    0.5,
    NaN,
    Infinity,
    null,
    "0",
    2,
    Number.MAX_SAFE_INTEGER + 1,
  ]) {
    expect(() =>
      createWorkbookEditor({
        ...initial,
        revision: 1,
        contentRevision,
      } as Workbook),
    ).toThrow(/revision/i);
  }
});

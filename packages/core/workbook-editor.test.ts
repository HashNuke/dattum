import { expect, it, vi } from "vitest";
import {
  createSpreadsheet,
  createWorkbook,
  createWorkbookEditor,
  type ChangeSet,
  type WorkbookEditor,
} from "./src/index.js";

const book = createWorkbook([{ id: "s", name: "Inventory" }]);
const at = { row: 0, column: 0, sheetId: "s" };
it("keeps the dedicated workbook path equivalent for changes, history and validation", () => {
  const script = (editor: WorkbookEditor) => {
    const events: ChangeSet[] = [];
    const off = editor.subscribeChanges((change) => events.push(change));
    const remove = editor.registerValidator((changes) =>
      changes[0]?.value === "!"
        ? [
            {
              code: "name",
              field: "value",
              message: "Use a name",
              operationIndex: 0,
            },
          ]
        : [],
    );
    editor.apply(0, [{ ...at, value: "Tea" }]);
    expect(() => editor.apply(1, [{ ...at, value: "!" }])).toThrow(
      "Use a name",
    );
    editor.applyFormulas(1, [{ ...at, column: 1, formula: "1+2" }]);
    editor.undo();
    editor.redo();
    expect(editor.getChangeRevision()).toBe(4);
    remove();
    off();
    return { events, book: editor.getWorkbook(), history: editor.history() };
  };
  expect(script(createWorkbookEditor(book))).toEqual(
    script(createSpreadsheet({ workbook: book })),
  );
});
it("never exposes the internal entry writer through extra JavaScript arguments", () => {
  const attach = vi.fn();
  const editor = Reflect.apply(createWorkbookEditor, undefined, [book, attach]);
  expect(editor.getWorkbook()).toEqual(book);
  expect(attach).not.toHaveBeenCalled();
  expect(() => createWorkbookEditor({ ...book, sheets: [] })).toThrow();
});

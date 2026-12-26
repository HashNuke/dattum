import { it, expect, vi } from "vitest";
import {
  createCommand,
  createWorkbook,
  createSpreadsheet,
  createWorkbookPresenter,
  previewPaste,
  type WorkbookValidator,
} from "./src/index.js";
const a = { row: 1, column: 1, sheetId: "s", value: 1 };
function setup() {
  return createSpreadsheet({
    workbook: createWorkbook([{ id: "s", name: "Inventory", cells: [a] }]),
  });
}
const rule: WorkbookValidator = (changes) => {
  const operationIndex = changes.findIndex(
    (c) => c.column === 1 && Number(c.value) < 0,
  );
  return operationIndex < 0
    ? []
    : [
        {
          code: "negative",
          message: "Stock must be nonnegative",
          operationIndex,
          field: "value",
        },
      ];
};
it("revalidates every edit path, protects the pending batch and preserves history on veto", () => {
  const editor = setup(),
    presenter = createWorkbookPresenter(editor);
  const paste = () =>
    previewPaste(editor, {
      anchor: a,
      extent: a,
      sheetId: "s",
      text: "-1",
      transactionId: "p",
    });
  const p = paste();
  if (!p.ok) throw Error();
  const remove = editor.registerValidator(rule);
  expect(() => editor.commit(p.previewId)).toThrow(/nonnegative/);
  expect(paste()).toMatchObject({ ok: false, error: { code: "negative" } });
  expect(() =>
    editor.apply(0, [
      { ...a, column: 2 },
      { ...a, value: -1 },
    ]),
  ).toThrow();
  presenter.select(a);
  presenter.draft("-1");
  expect(presenter.commit()).toBe(false);
  expect(presenter.getSnapshot().error).toMatch(/nonnegative/);
  expect(editor.history().cells).toBe(0);
  remove();
  expect(presenter.commit()).toBe(true);
  editor.apply(1, [a]);
  const stop = editor.registerValidator(rule);
  expect(() => editor.undo()).toThrow();
  expect(editor.history().undo).toBe(2);
  stop();
  editor.undo();
  editor.undo();
  editor.registerValidator(rule);
  expect(() => editor.redo()).toThrow();
  expect(editor.history().redo).toBe(2);
  presenter.dispose();
});
it("prevents reentrant changes and rule removal, releasing only the given registration", () => {
  const editor = setup();
  const release = editor.subscribe(() => {});
  const releaseChanges = editor.subscribeChanges(() => {});
  const callback = vi.fn<WorkbookValidator>((changes, book) => {
    expect(
      Object.isFrozen(changes) &&
        Object.isFrozen(changes[0]) &&
        Object.isFrozen(book),
    ).toBe(true);
    expect(() => editor.apply(0, [a])).toThrow(/during/);
    expect(() => editor.undo()).toThrow(/during/);
    expect(() => stop()).toThrow(/during/);
    expect(() => editor.subscribe(() => {})).toThrow(/during/);
    expect(() => editor.subscribeChanges(() => {})).toThrow(/during/);
    expect(releaseChanges).toThrow(/during/);
    expect(release).toThrow(/during/);
    return [];
  });
  const first = editor.registerValidator(callback),
    stop = editor.registerValidator(callback);
  first();
  first();
  editor.apply(0, [{ ...a, value: 2 }]);
  expect(callback).toHaveBeenCalledOnce();
  stop();
  editor.apply(1, [a]);
  expect(callback).toHaveBeenCalledOnce();
});
it("uses typed command identity and repeatable cleanup even for the same handler", () => {
  const editor = setup(),
    cmd = createCommand<number>("restock");
  const handler = vi.fn(() => true);
  const a = editor.registerCommand(cmd, handler),
    b = editor.registerCommand(cmd, handler);
  a();
  a();
  editor.registerCommand(cmd, () => false);
  expect(editor.dispatchCommand(cmd, 2)).toBe(true);
  expect(handler).toHaveBeenCalledExactlyOnceWith(2);
  b();
  expect(editor.dispatchCommand(cmd, 3)).toBe(false);
});

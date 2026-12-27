import { expect, it, vi } from "vitest";
import {
  createAuthoredWorkbook,
  createWorkbook,
  createWorkbookEditor,
  createWorkbookPresenter,
  readStoredCell,
  type ChangeSet,
  type SheetDelta,
} from "./src/index.js";

const book = createWorkbook([
  { id: "sheet-1", name: "sHEet 1", cells: [{ row: 0, column: 0, value: 17 }] },
  { id: "report", name: "Sheet 3" },
]);
function setup() {
  return createAuthoredWorkbook({
    source: "new",
    workbook: book,
    sheets: true,
  });
}

it("keeps appending separate from edit and formula permissions", () => {
  const plain = createAuthoredWorkbook({
    source: "new",
    workbook: book,
    formulas: true,
  });
  expect(plain).not.toHaveProperty("sheets");
  expect(createWorkbookEditor(book)).not.toHaveProperty("sheets");
  const grant = setup();
  expect(grant.entry).not.toHaveProperty("add");
  expect(Object.isFrozen(grant.sheets)).toBe(true);
  expect(() =>
    createAuthoredWorkbook({
      source: "new",
      workbook: book,
      sheets: 1 as never,
    }),
  ).toThrow(/Boolean/);
});
it("appends a blank sheet with a stable identity and delivers one sparse delta per revision", () => {
  const { editor, sheets } = setup();
  const events: ChangeSet[] = [];
  const checks: SheetDelta[] = [];
  const original = editor.getWorkbook();
  editor.subscribeChanges((c) => events.push(c));
  editor.registerValidator((changes, current, f, l, c, t, sheet) => {
    expect(current).toBe(editor.getWorkbook());
    if (sheet) {
      expect(changes).toHaveLength(0);
      expect(Object.isFrozen(sheet)).toBe(true);
      checks.push(sheet);
    }
    return [];
  });
  const added = sheets.add(0);
  const id = added.sheetId;
  expect(added.revision).toBe(1);
  expect(id).not.toBe("sheet-1");
  const after = editor.getWorkbook();
  expect(after.sheets[0]).toBe(original.sheets[0]);
  expect(after.sheets[1]).toBe(original.sheets[1]);
  expect(after.sheets[2]).toMatchObject({
    name: "Sheet 2",
    id,
    rows: 0,
    columns: 0,
  });
  expect(Object.isFrozen(after.sheets[2].blocks)).toBe(true);
  expect(editor.history()).toEqual({ undo: 1, redo: 0, cells: 0 });
  const delta = { action: "add", index: 2, id, name: "Sheet 2" };
  expect(events).toHaveLength(1);
  expect(events[0].sheet).toEqual(delta);
  expect(events[0].changes).toHaveLength(0);
  expect(editor.undo()).toBe(true);
  expect(editor.getWorkbook().sheets).toEqual(original.sheets);
  expect(editor.redo()).toBe(true);
  expect(editor.getWorkbook().sheets).toEqual(after.sheets);
  expect(events.map((e) => e.sheet)).toEqual([
    delta,
    { ...delta, action: "remove" },
    delta,
  ]);
  expect(checks).toEqual(events.map((e) => e.sheet));
  expect(editor.getStructureRevision()).toBe(3);
  expect(sheets.add(3).sheetId).not.toBe(id);
  expect(editor.getWorkbook().sheets[3].name).toBe("Sheet 4");
});
it("restores writes in order and never recycles an undone identity", () => {
  const { editor, sheets, entry } = setup();
  const { sheetId } = sheets.add(0);
  const at = { sheetId, row: 7, column: 1 };
  entry.apply(1, at, "5");
  editor.undo();
  editor.undo();
  expect(editor.getWorkbook().sheets).toHaveLength(2);
  editor.redo();
  editor.redo();
  expect(readStoredCell(editor.getWorkbook().sheets[2], at)).toBe(5);
  editor.undo();
  editor.undo();
  const replacement = sheets.add(8);
  expect(replacement.sheetId).not.toBe(sheetId);
  expect(editor.getWorkbook().sheets[2].name).toBe("Sheet 2");
  expect(editor.canRedo()).toBe(false);
});
it("rejects stale adds, failed validators and reentrancy without losing history or a redo", () => {
  const { editor, sheets } = setup();
  const watch = vi.fn();
  editor.subscribeChanges(watch);
  const block = () =>
    editor.registerValidator((_, book, f, l, c, t, delta) => {
      if (!delta) return [];
      expect(() => sheets.add(book.revision)).toThrow(/validation/);
      return [
        { code: "policy", field: "value", message: "blocked " + delta.action },
      ];
    });
  function reject(action: () => unknown, error: RegExp) {
    const before = editor.getWorkbook(),
      history = editor.history(),
      structure = editor.getStructureRevision(),
      count = watch.mock.calls.length;
    expect(action).toThrow(error);
    expect(editor.getWorkbook()).toBe(before);
    expect(editor.history()).toEqual(history);
    expect(editor.getStructureRevision()).toBe(structure);
    expect(watch).toHaveBeenCalledTimes(count);
  }
  let release = block();
  reject(() => sheets.add(0), /blocked add/);
  release();
  sheets.add(0);
  reject(() => sheets.add(0), /stale/i);
  release = block();
  reject(() => editor.undo(), /blocked remove/);
  release();
  editor.undo();
  release = block();
  reject(() => editor.redo(), /blocked add/);
  reject(() => sheets.add(2), /blocked add/);
  release();
  expect(editor.redo()).toBe(true);
});
it("stops at the current file budget without moving any views", () => {
  const { editor, sheets, entry } = createAuthoredWorkbook({
    source: "new",
    sheets: true,
    formulas: true,
    workbook: createWorkbook(
      Array.from({ length: 127 }, (_, i) => ({
        id: String(i),
        name: "Sheet " + (i + 1),
      })),
    ),
  });
  const p = createWorkbookPresenter(editor, { entry });
  sheets.add(0);
  const before = p.getSnapshot();
  expect(before.book.sheets[127].name).toBe("Sheet 128");
  expect(() => sheets.add(1)).toThrow(/128/);
  expect(p.getSnapshot()).toBe(before);
  p.dispose();
});

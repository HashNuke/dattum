import { it, expect, vi } from "vitest";
import {
  createDirtyTracker,
  createWorkbook,
  createSpreadsheet,
  createSchemaSession,
  SET_CELL_COMMAND,
} from "./src/index.js";
const a = { row: 0, column: 0, sheetId: "s" };
function sample() {
  return createSpreadsheet({
    workbook: createWorkbook([
      { id: "s", name: "Inventory", cells: [{ ...a, value: 0 }] },
    ]),
  });
}
it("tracks canonical values incrementally, reverses undo and unsubscribes independently", () => {
  const editor = sample(),
    tracker = createDirtyTracker(editor),
    other = createDirtyTracker(editor);
  const changed = vi.fn(),
    off = tracker.subscribe(changed);
  editor.apply(0, [
    { ...a, value: undefined },
    { ...a, column: 1, value: false },
  ]);
  expect(tracker.getSnapshot()).toMatchObject({
    dirty: true,
    count: 2,
    schema: false,
    revision: 1,
  });
  expect(tracker.hasSheet("s")).toBe(true);
  expect(tracker.hasRow({ sheetId: "s", row: 0 })).toBe(true);
  expect(tracker.hasCell(a)).toBe(true);
  expect(tracker.list(1)).toEqual([a]);
  expect(changed).toHaveBeenCalledTimes(1);
  editor.undo();
  expect(tracker.getSnapshot().dirty).toBe(false);
  other.dispose();
  other.dispose();
  off();
  off();
  editor.redo();
  expect(tracker.getSnapshot().count).toBe(2);
  expect(other.getSnapshot().count).toBe(0);
  expect(changed).toHaveBeenCalledTimes(2);
  expect(() => tracker.list(10001)).toThrow();
});
it("acknowledges exactly the saved revision even when later edits return to the old baseline", () => {
  const editor = sample(),
    t = createDirtyTracker(editor);
  editor.apply(0, [{ ...a, value: 1 }]);
  const save = t.checkpoint();
  editor.undo();
  expect(t.getSnapshot().dirty).toBe(false);
  expect(t.acknowledge(save)).toBe(true);
  expect(t.hasCell(a)).toBe(true);
  editor.redo();
  expect(t.hasCell(a)).toBe(false);
  editor.apply(3, [{ ...a, value: 2 }]);
  const old = t.checkpoint(),
    latest = t.checkpoint();
  expect(t.acknowledge(old)).toBe(false);
  expect(t.fail(latest)).toBe(true);
  expect(t.getSnapshot().dirty).toBe(true);
  expect(t.acknowledge(latest)).toBe(false);
  const next = t.checkpoint();
  editor.apply(4, [{ ...a, column: 1, value: "later" }]);
  t.acknowledge(next);
  expect(t.list()).toEqual([{ ...a, column: 1 }]);
});
it("tracks schema-only saves and field identity across sort and revision changes", () => {
  const editor = createSchemaSession({
    strict: true,
    columns: [{ field: "x", type: "text", title: "X", nullable: true }],
    rows: [
      { id: "b", x: null },
      { id: "a", x: "" },
    ],
  });
  const t = createDirtyTracker(editor);
  const rename = editor.previewColumn({
    field: "x",
    type: "text",
    title: "Label",
    nullable: true,
  });
  if (!rename.ok) throw Error();
  rename.commit();
  expect(t.getSnapshot()).toMatchObject({
    schema: true,
    dirty: true,
    count: 0,
  });
  editor.undo();
  expect(t.getSnapshot().dirty).toBe(false);
  editor.redo();
  t.acknowledge(t.checkpoint());
  editor.undo();
  expect(t.getSnapshot().schema).toBe(true);
  editor.redo();
  expect(t.getSnapshot().schema).toBe(false);
  const key = { id: "b", field: "x" };
  editor.setField({ ...key, value: "" });
  editor.sort("x");
  expect(t.hasCell(key)).toBe(true);
  expect(t.hasRow({ id: "b" })).toBe(true);
  editor.setField({ ...key, value: null });
  expect(t.getSnapshot().dirty).toBe(false);
});
it("does not mark single-sheet navigation or returns to blank", () => {
  const editor = createSpreadsheet({ rows: 2, columns: 2 });
  const t = createDirtyTracker(editor);
  editor.dispatchCommand(SET_CELL_COMMAND, { row: 0, column: 0, value: "A" });
  expect(t.hasCell({ row: 0, column: 0 })).toBe(true);
  editor.dispatchCommand(SET_CELL_COMMAND, { row: 0, column: 0, value: "" });
  expect(t.getSnapshot().dirty).toBe(false);
});
it("retains the snapshot captured immediately before a save observer edits", () => {
  const editor = sample(),
    t = createDirtyTracker(editor);
  editor.apply(0, [{ ...a, value: 1 }]);
  let edited = false;
  t.subscribe(() => {
    if (!edited && t.getSnapshot().saving) {
      edited = true;
      editor.apply(1, [{ ...a, value: 2 }]);
    }
  });
  const captured = editor.getWorkbook();
  const token = t.checkpoint();
  expect(token.revision).toBe(captured.revision);
  expect(t.acknowledge(token)).toBe(true);
  expect(t.hasCell(a)).toBe(true);
  editor.undo();
  expect(t.getSnapshot().dirty).toBe(false);
});

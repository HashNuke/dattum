import { test, expect, vi } from "vitest";
import {
  createSpreadsheet,
  createDataGrid,
  SET_CELL_COMMAND,
  SET_FIELD_COMMAND,
  SELECT_CELL_COMMAND,
} from "./src/index";
test("commands can intercept edits, snapshots remain immutable and listeners detach", () => {
  const editor = createSpreadsheet({ columns: 27 });
  const original = editor.getState();
  const listener = vi.fn();
  const unsubscribe = editor.subscribe(listener);
  const remove = editor.registerCommand(SET_CELL_COMMAND, () => true);
  const edit = { row: 1, column: 26, value: "Tea" };
  editor.dispatchCommand(SET_CELL_COMMAND, edit);
  expect(editor.getState()).toBe(original);
  remove();
  editor.dispatchCommand(SET_CELL_COMMAND, edit);
  expect(editor.getState().data).toMatchObject({ cells: { AA2: "Tea" } });
  expect(original.data).toMatchObject({ cells: {} });
  unsubscribe();
  editor.dispatchCommand(SET_CELL_COMMAND, { ...edit, value: "" });
  expect(listener).toHaveBeenCalledTimes(1);
  expect(editor.getState().data).toEqual({ kind: "spreadsheet", cells: {} });
  expect(
    editor.dispatchCommand(SELECT_CELL_COMMAND, { row: -1, column: 0 }),
  ).toBe(false);
  expect(
    editor.dispatchCommand(SET_FIELD_COMMAND, {
      id: "1",
      field: "item",
      value: "",
    }),
  ).toBe(false);
});
test("record IDs must be unique and cannot be edited", () => {
  const row = { id: "1", item: "Tea" };
  const columns = [{ field: "item", title: "Item" }];
  expect(() => createDataGrid({ columns, rows: [row, row] })).toThrow();
  const editor = createDataGrid({ columns, rows: [row] });
  expect(
    editor.dispatchCommand(SET_FIELD_COMMAND, {
      id: "1",
      field: "id",
      value: "2",
    }),
  ).toBe(false);
  expect(
    editor.dispatchCommand(SET_CELL_COMMAND, { row: 0, column: 0, value: "1" }),
  ).toBe(false);
});

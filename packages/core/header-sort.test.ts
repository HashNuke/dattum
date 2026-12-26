import { it, expect } from "vitest";
import {
  createDataGrid,
  createGridPresenter,
  createRecordPresenter,
  RESET_SORT_COMMAND,
  SET_FIELD_COMMAND,
} from "./src/index.js";

const columns = [
  { field: "x", title: "Name", type: "text" as const },
  { field: "y", title: "Value", type: "text" as const },
];
const rows = [
  { id: "b", x: "Berry", y: "1" },
  { id: "a", x: "Apple", y: "1" },
  { id: "c", x: "Citrus", y: "0" },
];
it("cycles headers and restores original tie order, selected IDs and edited values", () => {
  const editor = createDataGrid({ columns, rows });
  const p = createGridPresenter(editor);
  const ids = () => {
    const { data } = editor.getState();
    return data.kind === "table" && data.rows.map((r) => r.id);
  };
  const sort = (field: string) => p.send({ type: "sort", field });
  sort("x");
  expect(ids()).toEqual(["a", "b", "c"]);
  sort("y");
  expect(ids()).toEqual(["c", "b", "a"]);
  sort("y");
  expect(ids()).toEqual(["b", "a", "c"]);
  editor.dispatchCommand(SET_FIELD_COMMAND, {
    id: "a",
    field: "x",
    value: "Edited",
  });
  sort("y");
  expect(ids()).toEqual(["b", "a", "c"]);
  expect(p.getSnapshot().sort).toBeUndefined();
  expect(p.getSnapshot().display.read({ row: 1, column: 0 })).toBe("Edited");
  expect(p.getSnapshot().selection.row).toBe(0);
  p.dispose();
});
it("resets a strict header without changing history or dropping an in-flight draft", () => {
  const editor = createDataGrid({ strict: true, columns, rows });
  const p = createRecordPresenter(editor);
  p.input("Updated");
  p.sort("x");
  expect(p.getSnapshot().index).toBe(1);
  p.sort("x");
  p.sort("x");
  expect(p.getSnapshot().state.sort).toBeUndefined();
  expect(p.getSnapshot().index).toBe(0);
  expect(p.getSnapshot().state.revision).toBe(0);
  expect(p.commit()).toBe(true);
  expect(editor.getField({ id: "b", field: "x" })).toBe("Updated");
  p.sort("x");
  expect(editor.dispatchCommand(RESET_SORT_COMMAND, undefined)).toBe(true);
  expect(editor.getState().rows.map((r) => r.id)).toEqual(["b", "a", "c"]);
  p.dispose();
});

import { expect, it } from "vitest";
import {
  createDataGrid,
  createSpreadsheet,
  SET_CELL_COMMAND,
  RESET_SORT_COMMAND,
  SET_FIELD_COMMAND,
  SORT_COMMAND,
  SELECT_CELL_COMMAND,
} from "./src/index.js";

it("keeps disjoint handlers and extension priority on standalone sheets and records", () => {
  const sheet = createSpreadsheet();
  const data = createDataGrid({
    columns: [{ field: "name", title: "Name" }],
    rows: [
      { id: "a", name: "Tea" },
      { id: "b", name: "Coffee" },
    ],
  });
  const edit = { value: "Milk", id: "a", field: "name" };
  expect(sheet.dispatchCommand(SET_FIELD_COMMAND, edit)).toBe(false);
  expect(sheet.dispatchCommand(RESET_SORT_COMMAND, undefined)).toBe(false);
  expect(
    data.dispatchCommand(SET_CELL_COMMAND, {
      row: 0,
      column: 0,
      value: "Milk",
    }),
  ).toBe(false);
  const seen: string[] = [];
  const stop = data.registerCommand(SET_FIELD_COMMAND, () => {
    seen.push("host");
    return false;
  });
  const stopNew = data.registerCommand(SET_FIELD_COMMAND, () => {
    seen.push("new");
    return true;
  });
  expect(data.dispatchCommand(SET_FIELD_COMMAND, edit)).toBe(true);
  expect(seen).toEqual(["new"]);
  expect(data.getChangeRevision()).toBe(0);
  stopNew();
  data.dispatchCommand(SELECT_CELL_COMMAND, { row: 0, column: 0 });
  data.dispatchCommand(SORT_COMMAND, { field: "name", descending: false });
  expect(data.getState().selection.row).toBe(1);
  const off = data.subscribe(() => seen.push("render"));
  data.subscribeChanges((batch) => {
    seen.push("change " + batch.revision);
    off();
  });
  expect(
    data.dispatchCommand(SET_FIELD_COMMAND, { ...edit, value: "Apple" }),
  ).toBe(true);
  expect(data.getState().selection.row).toBe(0);
  expect(
    data.dispatchCommand(SET_FIELD_COMMAND, { ...edit, value: "Apple" }),
  ).toBe(true);
  expect(data.getChangeRevision()).toBe(1);
  expect(seen).toEqual(["new", "host", "change 1", "host"]);
  stop();
  data.dispatchCommand(RESET_SORT_COMMAND, undefined);
  expect(data.getState().data).toMatchObject({
    rows: [
      { id: "a", name: "Apple" },
      { id: "b", name: "Coffee" },
    ],
  });
});
it("takes the sheet snapshot after reading the payload so a nested edit survives", () => {
  const sheet = createSpreadsheet();
  let calls = 0;
  sheet.dispatchCommand(SET_CELL_COMMAND, {
    row: 0,
    column: 0,
    get value() {
      if (!calls++)
        sheet.dispatchCommand(SET_CELL_COMMAND, {
          row: 0,
          column: 1,
          value: "nested",
        });
      return "outer";
    },
  });
  expect(sheet.getState().data).toMatchObject({
    cells: { A1: "outer", B1: "nested" },
  });
  expect(sheet.getChangeRevision()).toBe(2);
  expect(calls).toBe(1);
});

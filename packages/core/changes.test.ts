import { expect, it } from "vitest";
import {
  createWorkbook,
  createSpreadsheet,
  createDataGrid,
  createSchemaSession,
  SET_FIELD_COMMAND,
  SET_CELL_COMMAND,
  SORT_COMMAND,
  type ChangeSet,
} from "./src/index.js";
const a = { row: 0, column: 0, sheetId: "s" };
it("reports committed changes once with transaction ID and ordered undo/redo", () => {
  const editor = createSpreadsheet({
    workbook: createWorkbook([{ id: "s", name: "Inventory" }]),
  });
  const events: ChangeSet[] = [];
  const off = editor.subscribeChanges((e) => events.push(e));
  const request = {
    version: 1 as const,
    transactionId: "test",
    baseRevision: 0,
    operations: [
      { ...a, kind: "setCell" as const, value: false, expected: undefined },
      {
        ...a,
        column: 1,
        kind: "setCell" as const,
        value: 0,
        expected: undefined,
      },
    ],
  };
  const preview = editor.preview(request);
  if (!preview.ok) throw Error();
  expect(events).toHaveLength(0);
  editor.commit(preview.previewId);
  editor.commit(preview.previewId);
  editor.apply(1, [{ ...a, value: false }]);
  expect(() => editor.apply(1, [{ ...a, value: "oops" }])).toThrow();
  editor.undo();
  editor.redo();
  expect(events.map((e) => e.origin)).toEqual(["apply", "undo", "redo"]);
  expect(events[0]).toMatchObject({ revision: 1, transactionId: "test" });
  expect(events[0].changes).toHaveLength(2);
  expect(events[1].changes[0]).toMatchObject({
    ...a,
    previous: false,
    value: undefined,
  });
  expect(Object.isFrozen(events[0].changes[0])).toBe(true);
  off();
  off();
  editor.undo();
  expect(events).toHaveLength(3);
});
it("tracks stable fields across sorting, undo and schema-only updates", () => {
  const grid = createSchemaSession({
    strict: true,
    columns: [{ field: "x", type: "text", title: "X" }],
    rows: [
      { id: "b", x: "2" },
      { id: "a", x: "1" },
    ],
  });
  const events: ChangeSet[] = [];
  grid.subscribeChanges((e) => events.push(e));
  grid.sort("x");
  grid.apply(0, [
    { id: "a", field: "x", value: "" },
    { id: "b", field: "x", value: "3" },
  ]);
  grid.undo();
  grid.redo();
  const review = grid.previewColumn({
    field: "x",
    type: "text",
    title: "Label",
  });
  if (!review.ok) throw Error();
  review.commit();
  expect(events.map((e) => e.origin)).toEqual([
    "apply",
    "undo",
    "redo",
    "schema",
  ]);
  expect(events[1].changes).toContainEqual({
    id: "a",
    field: "x",
    previous: "",
    value: "1",
  });
  expect(events[3].changes).toHaveLength(0);
  expect(events[3].schema).toBeDefined();
});
it("keeps nested writes in revision order for independent consumers", () => {
  const editor = createSpreadsheet({ rows: 2, columns: 1 });
  const events: ChangeSet[] = [];
  editor.subscribeChanges((e) => {
    if (e.revision === 1)
      editor.dispatchCommand(SET_CELL_COMMAND, {
        row: 1,
        column: 0,
        value: "2",
      });
  });
  editor.subscribeChanges((e) => events.push(e));
  editor.dispatchCommand(SET_CELL_COMMAND, { ...a, value: "1" });
  expect(events.map((e) => e.revision)).toEqual([1, 2]);
});
it("reports flexible field writes but skips view updates", () => {
  const editor = createDataGrid({
    columns: [{ field: "x", title: "X" }],
    rows: [{ id: "z", x: "Z" }],
  });
  const events: ChangeSet[] = [];
  editor.subscribeChanges((e) => events.push(e));
  editor.dispatchCommand(SORT_COMMAND, { field: "x", descending: true });
  editor.dispatchCommand(SET_FIELD_COMMAND, {
    id: "z",
    field: "x",
    value: "A",
  });
  expect(events).toHaveLength(1);
  expect(events[0].changes[0]).toEqual({
    id: "z",
    field: "x",
    previous: "Z",
    value: "A",
  });
});

it("guards each subscription and cleanup during a workbook transaction", () => {
  const editor = createSpreadsheet({
    workbook: createWorkbook([{ id: "s", name: "Inventory" }]),
  });
  const seen: number[] = [];
  const listener = ({ revision }: ChangeSet) => seen.push(revision);
  const first = editor.subscribeChanges(listener);
  const second = editor.subscribeChanges(listener);
  let renders = 0;
  const unsubscribe = editor.subscribe(() => renders++);
  const validate = () => {
    for (const action of [
      first,
      second,
      unsubscribe,
      remove,
      () => editor.subscribeChanges(listener),
      () => editor.subscribe(() => {}),
      () => editor.registerValidator(() => []),
    ]) {
      expect(action).toThrow(/validation/);
    }
    return [];
  };
  const remove = editor.registerValidator(validate);
  editor.apply(0, [{ ...a, value: 1 }]);
  remove();
  first();
  first();
  editor.undo();
  second();
  unsubscribe();
  editor.redo();
  expect(seen).toEqual([1, 1, 2]);
  expect(renders).toBe(2);
});

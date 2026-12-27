import { workbookEditor } from "./src/transactions.js";
import { expect, it } from "vitest";
import {
  createDirtyTracker,
  createWorkbook,
  type SheetDelta,
  type ValueChange,
} from "./src/index.js";
import { changeFeed } from "./src/changes.js";
import { sheetObservers } from "./src/sheet-creation.js";

const at = { sheetId: "b", row: 0, column: 0 };
const sheets = [
  { id: "a", name: "Sales" },
  { id: "b", name: "Inventory", cells: [{ ...at, value: 1 }] },
  { id: "c", name: "Products" },
];
const b = { id: "b", name: "Inventory", index: 1 };

function change(id: string, hidden: boolean): SheetDelta {
  const index = sheets.findIndex((s) => s.id === id);
  return {
    id,
    index,
    name: sheets[index].name,
    action: "visibility",
    previous: hidden ? "visible" : "hidden",
    value: hidden ? "hidden" : "visible",
  };
}

function setup() {
  const feed = changeFeed();
  let revision = 0;
  const tracker = createDirtyTracker({
    ...feed,
    getChangeRevision: () => revision,
  });
  function emit(sheet?: SheetDelta, changes: ValueChange[] = []) {
    feed.emit({ revision: ++revision, changes, origin: "apply", sheet });
  }
  return { emit, tracker };
}

it("changes just the target sheet, keeps its stored blocks and inverts the exact transition", () => {
  const original = createWorkbook(sheets).sheets;
  const next = [...original];
  const observers = sheetObservers();
  const hide = change("b", true);
  observers.apply(next, hide);
  expect(next).toHaveLength(3);
  expect(next[0]).toBe(original[0]);
  expect(next[2]).toBe(original[2]);
  expect(next[1].visibility).toBe("hidden");
  expect(next[1].blocks).toBe(original[1].blocks);
  expect(Object.isFrozen(next[1])).toBe(true);
  const show = observers.invert(hide);
  expect(Object.isFrozen(show)).toBe(true);
  expect(show).toStrictEqual(change("b", false));
  observers.apply(next, show);
  expect(next[1]).not.toHaveProperty("visibility");
  expect(next).toStrictEqual(original);
  expect(observers.invert(show)).toStrictEqual(hide);
});

it("tracks visibility independently per ID without adding or removing dirty cells", () => {
  const { emit, tracker } = setup();
  emit(undefined, [{ ...at, previous: 1, value: 8 }]);
  emit(change("a", true));
  emit(change("b", true));
  expect(tracker.getSnapshot()).toMatchObject({
    sheets: false,
    visibility: true,
    count: 1,
  });
  expect(tracker.listSheet("b")).toEqual([at]);
  emit(change("a", false));
  expect(tracker.getSnapshot().visibility).toBe(true);
  emit(change("b", false));
  expect(tracker.getSnapshot()).toMatchObject({
    sheets: false,
    visibility: false,
    count: 1,
    dirty: true,
  });
  emit(undefined, [{ ...at, previous: 8, value: 1 }]);
  expect(tracker.getSnapshot().dirty).toBe(false);
  tracker.dispose();
});

it("compares pending saves with their own visibility and roster baselines", () => {
  const { emit, tracker } = setup();
  emit({ ...b, action: "add" });
  emit(change("b", true));
  const saved = tracker.checkpoint();
  emit(change("b", false));
  emit({ ...b, action: "remove" });
  expect(tracker.getSnapshot()).toMatchObject({ dirty: false, saving: true });
  expect(tracker.acknowledge(saved)).toBe(true);
  expect(tracker.getSnapshot()).toMatchObject({
    dirty: true,
    sheets: true,
    visibility: true,
    count: 0,
  });
  emit({ ...b, action: "add" });
  expect(tracker.getSnapshot()).toMatchObject({
    dirty: true,
    sheets: false,
    visibility: true,
  });
  const failed = tracker.checkpoint();
  emit(change("b", true));
  tracker.fail(failed);
  expect(tracker.getSnapshot()).toMatchObject({
    dirty: false,
    sheets: false,
    visibility: false,
  });
  tracker.dispose();
});

it("records the last content edit's document revision without changing address geometry", () => {
  let hide!: () => number;
  const editor = workbookEditor(
    createWorkbook(sheets),
    (_references, _proposals, prepare, publish) => {
      hide = () =>
        publish(
          prepare(
            0,
            [],
            "history",
            undefined,
            undefined,
            undefined,
            undefined,
            Object.freeze(change("b", true)),
          ),
          "apply",
        );
    },
    sheetObservers(),
  );
  const version = () => {
    const { revision, contentRevision = revision } = editor.getWorkbook();
    return [revision, contentRevision, editor.getStructureRevision()];
  };
  expect(version()).toEqual([0, 0, 0]);
  expect(hide()).toBe(1);
  expect(version()).toEqual([1, 0, 0]);
  editor.apply(1, [{ sheetId: "a", row: 0, column: 0, value: 12 }]);
  expect(version()).toEqual([2, 2, 0]);
  expect(editor.getWorkbook()).not.toHaveProperty("contentRevision");
  expect(editor.undo()).toBe(true);
  expect(version()).toEqual([3, 3, 0]);
  expect(editor.undo()).toBe(true);
  expect(version()).toEqual([4, 3, 0]);
  expect(editor.getWorkbook().sheets[1].visibility).toBeUndefined();
  expect(editor.redo()).toBe(true);
  expect(version()).toEqual([5, 3, 0]);
  expect(editor.redo()).toBe(true);
  expect(version()).toEqual([6, 6, 0]);
});

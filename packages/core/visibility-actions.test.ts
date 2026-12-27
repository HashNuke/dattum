import { expect, it, vi } from "vitest";
import {
  createDirtyTracker,
  createRestorableWorkbook,
  type ChangeSet,
  type WorkbookValidator,
} from "./src/index.js";
import { visibilitySession, visibilityBook } from "./visibility-session.js";

it("returns only ordinary hidden navigation labels on request and keeps their physical order", () => {
  const { editor, visibility: v } = visibilitySession();
  expect(v.editor).toBe(editor);
  expect(Object.isFrozen(v)).toBe(true);
  expect(v.getSnapshot()).toStrictEqual({
    revision: 0,
    hidden: 2,
    canHide: true,
    canShow: true,
    pending: false,
  });
  const rows = v.listHidden(" tax   R ");
  expect(rows).toStrictEqual([
    { id: "c", label: "1 · Tax Rates" },
    { id: "d", label: "2 · Tax  Rates" },
  ]);
  expect(v.listHidden("internal")).toEqual([]);
  expect(Object.isFrozen(rows)).toBe(true);
  expect(Object.isFrozen(rows[0])).toBe(true);
  expect(v.show(0, "c")).toEqual({ revision: 1, sheetId: "c" });
  expect(v.listHidden()).toEqual([{ id: "d", label: "Tax  Rates" }]);
  expect(editor.getWorkbook().sheets[2]).not.toHaveProperty("visibility");
  expect(editor.getWorkbook().sheets[4].visibility).toBe("veryHidden");
});

it("checks target, grant identity, revision and last visible tab before host validators", () => {
  const { editor, visibility: v } = visibilitySession();
  const rule = vi.fn(() => []);
  editor.registerValidator(rule);
  const before = editor.getWorkbook();
  const forged = { ...v, editor: visibilitySession().editor };
  for (const fn of [
    () => v.show(0, "a"),
    () => v.show(0, "e"),
    () => v.hide!(0, "c"),
    () => v.hide!(0, "e"),
    () => v.show(0, "gone"),
    () => forged.show(0, "c"),
    () => forged.hide!(0, "a"),
  ]) {
    expect(fn).toThrow(
      expect.objectContaining({
        code: "unavailable",
        message: "This worksheet action is unavailable.",
      }),
    );
  }
  expect(editor.getWorkbook()).toBe(before);
  expect(rule).not.toHaveBeenCalled();
  expect(v.hide!(0, "a")).toStrictEqual({ revision: 1, sheetId: "a" });
  expect(v.getSnapshot()).toMatchObject({
    canHide: false,
    canShow: true,
    hidden: 3,
  });
  expect(() => v.hide!(1, "b")).toThrow(
    expect.objectContaining({ code: "last-visible" }),
  );
  expect(() => v.show(0, "a")).toThrow(
    expect.objectContaining({ code: "stale" }),
  );
  expect(rule).toHaveBeenCalledOnce();
  expect(editor.history()).toEqual({ undo: 1, redo: 0, cells: 0 });
});

it("validates the frozen transition once per edit and rechecks both directions of history", () => {
  const { editor, visibility: v } = visibilitySession();
  const calls: ChangeSet[] = [];
  const before = editor.getWorkbook();
  const tracker = createDirtyTracker(editor);
  editor.subscribeChanges((batch) => calls.push(batch));
  const rule = vi.fn<WorkbookValidator>(() => []);
  editor.registerValidator(rule);
  v.hide!(0, "a");
  const hidden = editor.getWorkbook();
  const delta = {
    action: "visibility",
    id: "a",
    name: "Sales",
    index: 0,
    previous: "visible",
    value: "hidden",
  };
  expect(calls).toHaveLength(1);
  expect(calls[0]).toMatchObject({
    revision: 1,
    changes: [],
    origin: "apply",
    sheet: delta,
  });
  expect(Object.isFrozen(calls[0].sheet)).toBe(true);
  expect(rule).toHaveBeenCalledWith(
    [],
    before,
    undefined,
    undefined,
    undefined,
    undefined,
    calls[0].sheet,
  );
  expect(rule.mock.calls[0][6]).toBe(calls[0].sheet);
  expect(hidden.sheets[0].blocks).toBe(before.sheets[0].blocks);
  expect(hidden.sheets[1]).toBe(before.sheets[1]);
  expect(tracker.getSnapshot()).toMatchObject({
    visibility: true,
    sheets: false,
    count: 0,
  });
  const refuse = () => [
    { code: "policy", field: "visibility", message: "Locked by host" },
  ];
  rule.mockImplementationOnce(refuse);
  expect(() => editor.undo()).toThrow("Locked by host");
  expect(editor.getWorkbook()).toBe(hidden);
  expect(calls).toHaveLength(1);
  expect(editor.undo()).toBe(true);
  expect(calls[1].sheet).toStrictEqual({
    ...delta,
    previous: "hidden",
    value: "visible",
  });
  expect(tracker.getSnapshot().dirty).toBe(false);
  const saved = editor.getWorkbook();
  rule.mockImplementationOnce(refuse);
  expect(() => editor.redo()).toThrow("Locked by host");
  expect(editor.getWorkbook()).toBe(saved);
  expect(calls).toHaveLength(2);
  expect(editor.redo()).toBe(true);
  expect(calls[2].sheet).toStrictEqual(delta);
  expect(editor.getStructureRevision()).toBe(0);
  tracker.dispose();
});

it("preserves the redo branch across a failed nested write and rejects reused sheet names", () => {
  const { editor, sheets, visibility: v } = visibilitySession();
  const first = sheets.add(0);
  v.hide!(1, first.sheetId);
  editor.undo();
  editor.undo();
  const stop = editor.registerValidator(() => {
    v.show(4, "c");
    return [];
  });
  expect(() => v.hide!(4, "a")).toThrow(/validation/);
  stop();
  expect(editor.history()).toEqual({ undo: 0, redo: 2, cells: 0 });
  const next = sheets.add(4);
  expect(next.sheetId).not.toBe(first.sheetId);
  expect(() => v.hide!(5, first.sheetId)).toThrow(
    expect.objectContaining({ code: "unavailable" }),
  );
  expect(editor.canRedo()).toBe(false);
});

it("offers only explicit Show in an import session and permits reversal through history", () => {
  const { editor, visibility: v } = createRestorableWorkbook({
    source: "unprotected-import",
    workbook: visibilityBook,
  });
  expect(v).not.toHaveProperty("hide");
  expect(v.getSnapshot().canHide).toBe(false);
  v.show(0, "d");
  v.show(1, "c");
  expect(v.getSnapshot()).toMatchObject({
    hidden: 0,
    canShow: false,
    canHide: false,
  });
  expect(v.listHidden()).toEqual([]);
  expect(editor.undo()).toBe(true);
  expect(v.listHidden()).toEqual([{ id: "c", label: "Tax Rates" }]);
  expect(editor.redo()).toBe(true);
  expect(v.listHidden()).toEqual([]);
});

it("reports the same unavailability for missing and inaccessible IDs during validation", () => {
  const { editor, visibility: v } = visibilitySession();
  editor.registerValidator(() => {
    for (const action of [v.show, v.hide!]) {
      for (const id of ["missing", "e"]) {
        expect(() => action.call(v, 0, id)).toThrow(
          expect.objectContaining({ code: "unavailable" }),
        );
      }
    }
    return [];
  });
  expect(editor.apply(0, [{ sheetId: "b", row: 0, column: 0, value: 1 }])).toBe(
    1,
  );
});

it("disables exhausted workbooks and still refuses veryHidden like a missing sheet", () => {
  const revision = Number.MAX_SAFE_INTEGER;
  const book = visibilitySession().editor.getWorkbook();
  const { visibility: v } = visibilitySession({ ...book, revision });
  for (const id of ["missing", "e", "a"]) {
    expect(() => v.show(revision, id)).toThrow(
      expect.objectContaining({ code: "unavailable" }),
    );
  }
  expect(v.getSnapshot()).toMatchObject({
    revision,
    canHide: false,
    canShow: false,
  });
  expect(() => v.show(revision, "c")).toThrow("Revision exhausted");
});

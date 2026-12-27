import { expect, it, vi } from "vitest";
import {
  createNameBox,
  createWorkbookPresenter,
  createWorkbook,
  type WorkbookPresenter,
  type WorkbookEditor,
} from "./src/index.js";
import { visibilitySession } from "./visibility-session.js";

const book = createWorkbook([
  { id: "a", name: "Sales" },
  { id: "h", name: "Internal", visibility: "veryHidden" },
  { id: "b", name: "Stock" },
  { id: "c", name: "Summary" },
]);
function views() {
  const owner = visibilitySession(book);
  const first = createWorkbookPresenter(owner.editor);
  const second = createWorkbookPresenter(owner.editor);
  const third = createWorkbookPresenter(owner.editor);
  return { ...owner, first, second, third };
}
function active(...list: WorkbookPresenter[]) {
  return list.map((v) => v.getSnapshot().sheetId);
}

it("moves every affected view before notifying the feed and preserves both remembered selections", () => {
  const { editor, visibility: v, first, second, third } = views();
  first.select({ row: 7, column: 1 });
  first.extend({ row: 8, column: 2 });
  first.activate("b");
  first.select({ row: 3, column: 4 });
  second.activate("b");
  second.selectRow(4);
  third.activate("c");
  third.select({ row: 2, column: 3 });
  const updates: string[][] = [];
  editor.subscribeChanges(() => updates.push(active(first, second, third)));
  v.hide!(0, "b");
  expect(updates).toEqual([["a", "a", "c"]]);
  expect(first.getSnapshot()).toMatchObject({
    selection: { row: 7, column: 1 },
    extent: { row: 8, column: 2 },
    error: "",
  });
  expect(second.getSnapshot()).toMatchObject({
    selection: { row: 0, column: 0 },
    wholeRows: false,
  });
  expect(third.getSnapshot()).toMatchObject({
    sheetId: "c",
    selection: { row: 2, column: 3 },
  });
  expect(() => first.activate("b")).toThrow("Unknown sheet");
  v.show(1, "b");
  expect(active(first, second, third)).toEqual(["a", "a", "c"]);
  first.activate("b");
  second.activate("b");
  expect(first.getSnapshot().selection).toEqual({ row: 3, column: 4 });
  expect(second.getSnapshot()).toMatchObject({
    wholeRows: true,
    selection: { row: 4, column: 0 },
  });
  editor.undo();
  expect(active(first, second, third)).toEqual(["a", "a", "c"]);
  editor.redo();
  expect(active(first, second, third)).toEqual(["a", "a", "c"]);
  first.dispose();
  second.dispose();
  third.dispose();
});

it("uses the nearest following tab and keeps a nested latest decision for every session", () => {
  const { editor, visibility: v, first, second, third } = views();
  const snapshots: string[][] = [];
  editor.subscribeChanges(({ revision }) => {
    snapshots.push(active(first, second, third));
    if (revision === 1) {
      v.show(1, "a");
      first.activate("a");
      v.hide!(2, "b");
      third.activate("c");
    }
  });
  v.hide!(0, "a");
  expect(snapshots).toEqual([
    ["b", "b", "b"],
    ["a", "a", "c"],
    ["a", "a", "c"],
  ]);
  expect(active(first, second, third)).toEqual(["a", "a", "c"]);
  first.dispose();
  second.dispose();
  third.dispose();
});

it.each(["edit", "paste", "address"])(
  "refuses direct actions and both history directions during a different view's %s",
  (mode) => {
    const { editor, visibility: v, first, second, third } = views();
    v.hide!(0, "b");
    v.show(1, "b");
    editor.undo();
    const box = createNameBox(second);
    if (mode === "edit") second.draft("Unfinished");
    if (mode === "paste") expect(second.previewPaste("1\t2")).toBe(true);
    if (mode === "address") box.input("Stock!C2");
    const book = editor.getWorkbook(),
      before = second.getSnapshot(),
      address = box.read(),
      history = editor.history();
    const events = vi.fn();
    const rule = vi.fn(() => []);
    editor.subscribeChanges(events);
    editor.registerValidator(rule);
    for (const fn of [
      () => v.hide!(3, "a"),
      () => v.show(3, "b"),
      editor.undo,
      editor.redo,
    ]) {
      expect(fn).toThrow(expect.objectContaining({ code: "pending" }));
      expect(editor.getWorkbook()).toBe(book);
      expect(second.getSnapshot()).toBe(before);
      expect(box.read()).toEqual(address);
      expect(editor.history()).toEqual(history);
    }
    expect(v.getSnapshot()).toMatchObject({
      pending: true,
      canShow: false,
      canHide: false,
    });
    expect(rule).not.toHaveBeenCalled();
    expect(events).not.toHaveBeenCalled();
    second.dispose();
    expect(v.getSnapshot().pending).toBe(false);
    expect(editor.redo()).toBe(true);
    box.dispose();
    first.dispose();
    third.dispose();
  },
);

it("preserves the caller's own draft during a blocked visibility undo while normal undo still works", () => {
  const { editor, visibility: v, first, second, third } = views();
  editor.apply(0, [{ sheetId: "a", row: 0, column: 0, value: 1 }]);
  v.hide!(1, "b");
  first.draft("mine");
  first.undo();
  expect(first.getSnapshot()).toMatchObject({
    mode: "edit",
    draft: "mine",
    revision: 2,
  });
  first.cancel();
  first.undo();
  expect(editor.getWorkbook().revision).toBe(3);
  first.draft("discard on regular undo");
  first.undo();
  expect(first.getSnapshot()).toMatchObject({
    mode: "navigate",
    revision: 4,
    draft: "",
  });
  first.dispose();
  second.dispose();
  third.dispose();
});

it("rechecks pending inputs after all host validators and preserves a rejected branch", () => {
  const { editor, visibility: v, first, second, third } = views();
  v.hide!(0, "a");
  const snapshot = editor.getWorkbook(),
    prior = editor.history();
  const name = createNameBox(second);
  const stop = editor.registerValidator(() => {
    name.input("Summary!F9");
    return [];
  });
  expect(() => v.show(1, "a")).toThrow(
    expect.objectContaining({ code: "pending" }),
  );
  expect(name.read().text).toBe("Summary!F9");
  expect(editor.getWorkbook()).toBe(snapshot);
  expect(editor.history()).toEqual(prior);
  name.cancel();
  expect(() => editor.undo()).toThrow(
    expect.objectContaining({ code: "pending" }),
  );
  expect(editor.getWorkbook()).toBe(snapshot);
  stop();
  name.dispose();
  expect(editor.undo()).toBe(true);
  first.dispose();
  second.dispose();
  third.dispose();
});

it("checks registered views even when a host wraps both change subscriptions", () => {
  const { editor, visibility: v } = visibilitySession(book);
  const wrapped = createWorkbookPresenter({
    ...editor,
    getChangeRevision: () => editor.getChangeRevision(),
    subscribeChanges: editor.subscribeChanges.bind(editor),
  });
  wrapped.draft("draft");
  expect(() => v.hide!(0, "a")).toThrow(
    expect.objectContaining({ code: "pending" }),
  );
  wrapped.cancel();
  v.hide!(0, "a");
  expect(wrapped.getSnapshot().sheetId).toBe("b");
  wrapped.dispose();
});

it.each(["bound", "cleanup", "all"] as const)(
  "keeps the active view and roster history on a %s subscription facade",
  (mode) => {
    const { editor, visibility: v, sheets } = visibilitySession(book);
    // Binding methods to the host must not turn a live worksheet into an
    // unrelated document. Include a wrapper around public subscriptions.
    const wrapper = {
      ...editor,
      getWorkbook: editor.getWorkbook.bind(editor),
      getChangeRevision: editor.getChangeRevision.bind(editor),
      subscribeChanges: editor.subscribeChanges.bind(editor),
      ...(mode === "cleanup"
        ? {
            getChangeRevision: editor.getChangeRevision,
            subscribe(listener: () => void) {
              const release = editor.subscribe(() => listener());
              return () => release();
            },
          }
        : mode === "all"
          ? { subscribe: editor.subscribe.bind(editor) }
          : {}),
    };
    const p = createWorkbookPresenter(wrapper);
    try {
      p.select({ row: 3, column: 4 });
      p.draft("pending");
      expect(v.getSnapshot().pending).toBe(true);
      expect(() => v.hide!(0, "a")).toThrow(
        expect.objectContaining({ code: "pending" }),
      );
      expect(p.getSnapshot().draft).toBe("pending");
      p.cancel();
      v.hide!(0, "a");
      expect(p.getSnapshot()).toMatchObject({ sheetId: "b", error: "" });
      v.show(1, "a");
      p.activate("a");
      expect(p.getSnapshot().selection).toEqual({ row: 3, column: 4 });
      const added = sheets.add(2);
      p.activate(added.sheetId);
      p.undo();
      p.redo();
      expect(p.getSnapshot().sheetId).toBe(added.sheetId);
    } finally {
      p.dispose();
    }
  },
);

function opaque(editor: WorkbookEditor) {
  return {
    ...editor,
    registerValidator: editor.registerValidator.bind(editor),
    getWorkbook: editor.getWorkbook.bind(editor),
    getChangeRevision: editor.getChangeRevision.bind(editor),
    subscribeChanges: editor.subscribeChanges.bind(editor),
    subscribe(listener: () => void) {
      const release = editor.subscribe(() => listener());
      return () => release();
    },
  };
}

it("reactivates an appended sheet on redo even with an opaque worksheet facade", () => {
  const { editor, sheets } = visibilitySession(book);
  const p = createWorkbookPresenter(opaque(editor));
  try {
    const sheet = sheets.add(0);
    p.activate(sheet.sheetId);
    p.undo();
    p.redo();
    expect(p.getSnapshot().sheetId).toBe(sheet.sheetId);
  } finally {
    p.dispose();
  }
});

it("protects the draft and cursor through opaque forwarding even if a second editor starts on the same book", () => {
  const { editor, visibility: v } = visibilitySession(book);
  const other = visibilitySession(book);
  expect(other.editor.getWorkbook()).toBe(editor.getWorkbook());
  const p = createWorkbookPresenter(opaque(editor));
  try {
    p.select({ row: 3, column: 4 });
    p.draft("pending");
    expect(v.getSnapshot().pending).toBe(true);
    expect(other.visibility.getSnapshot().pending).toBe(false);
    other.visibility.hide!(0, "a");
    expect(() => v.hide!(0, "a")).toThrow(
      expect.objectContaining({ code: "pending" }),
    );
    expect(p.getSnapshot()).toMatchObject({ sheetId: "a", draft: "pending" });
    p.cancel();
    v.hide!(0, "a");
    expect(p.getSnapshot()).toMatchObject({ sheetId: "b", error: "" });
    v.show(1, "a");
    p.activate("a");
    expect(p.getSnapshot().selection).toEqual({ row: 3, column: 4 });
    p.draft("removed");
  } finally {
    p.dispose();
  }
  expect(v.getSnapshot().pending).toBe(false);
});

it("restores discovery after a synchronous nested presenter subscription", () => {
  const { editor, visibility: v } = visibilitySession(book);
  const other = visibilitySession(book);
  let inner!: WorkbookPresenter;
  const outer = createWorkbookPresenter({
    ...editor,
    subscribe(listener) {
      const stop = editor.subscribe(listener);
      inner = createWorkbookPresenter(other.editor);
      return stop;
    },
  });
  try {
    outer.draft("pending");
    expect(v.getSnapshot().pending).toBe(true);
    expect(other.visibility.getSnapshot().pending).toBe(false);
    other.visibility.hide!(0, "a");
    expect(inner.getSnapshot().sheetId).toBe("b");
    expect(outer.getSnapshot()).toMatchObject({
      sheetId: "a",
      draft: "pending",
    });
  } finally {
    outer.dispose();
    inner.dispose();
  }
});

it.each(["before", "after"])(
  "ignores an auxiliary subscription %s the main subscription to a shared starting book",
  (order) => {
    const { editor, visibility: v } = visibilitySession(book);
    const other = visibilitySession(book);
    const p = createWorkbookPresenter({
      ...editor,
      subscribe(listener) {
        const auxiliary = () => other.editor.subscribe(() => {});
        const first =
          order === "before" ? auxiliary() : editor.subscribe(listener);
        const second =
          order === "before" ? editor.subscribe(listener) : auxiliary();
        return () => {
          first();
          second();
        };
      },
    });
    try {
      p.draft("pending");
      expect(v.getSnapshot().pending).toBe(true);
      expect(other.visibility.getSnapshot().pending).toBe(false);
      other.visibility.hide!(0, "a");
      expect(() => v.hide!(0, "a")).toThrow(
        expect.objectContaining({ code: "pending" }),
      );
      expect(p.getSnapshot()).toMatchObject({ sheetId: "a", draft: "pending" });
    } finally {
      p.dispose();
    }
  },
);

it("enrolls a cached snapshot getter and forgets the cursor on actual removal", () => {
  const { editor, sheets, visibility: v } = visibilitySession(book);
  let cache = editor.getWorkbook();
  const p = createWorkbookPresenter({
    ...editor,
    getWorkbook() {
      if (cache.revision !== editor.getChangeRevision())
        cache = editor.getWorkbook();
      return cache;
    },
  });
  p.draft("pending");
  try {
    expect(v.getSnapshot().pending).toBe(true);
    expect(() => v.hide!(0, "a")).toThrow(
      expect.objectContaining({ code: "pending" }),
    );
    p.cancel();
    const added = sheets.add(0);
    p.activate(added.sheetId);
    p.select({ row: 10, column: 3 });
    p.activate("a");
    editor.undo();
    editor.redo();
    p.activate(added.sheetId);
    expect(p.getSnapshot().selection).toEqual({ row: 0, column: 0 });
  } finally {
    p.dispose();
  }
});

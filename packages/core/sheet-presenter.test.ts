import { expect, it, vi } from "vitest";
import {
  createAuthoredWorkbook,
  createWorkbook,
  createWorkbookPresenter,
  parseAddress,
} from "./src/index.js";

function setup() {
  const { editor, entry, sheets } = createAuthoredWorkbook({
    source: "new",
    sheets: true,
    workbook: createWorkbook([
      { id: "a", name: "Sales" },
      { id: "b", name: "Other" },
    ]),
  });
  const p = createWorkbookPresenter(editor, { entry });
  const other = createWorkbookPresenter(editor);
  const { sheetId } = sheets.add(0);
  return { editor, sheets, p, other, sheetId };
}

it.each(["draft", "paste"])(
  "reconciles all presenters and explains a lost %s when undo removes its target",
  (what) => {
    const { editor, p, other, sheetId } = setup();
    const errors = vi.spyOn(console, "error").mockImplementation(() => {});
    try {
      p.activate("b");
      p.select(parseAddress("C2"));
      p.activate(sheetId);
      other.activate(sheetId);
      other.select(parseAddress("D6"));
      if (what === "draft") other.draft("underway");
      else expect(other.previewPaste("5\t6")).toBe(true);
      p.undo();
      expect(errors).not.toHaveBeenCalled();
      expect(p.getSnapshot()).toMatchObject({
        sheetId: "b",
        selection: parseAddress("C2"),
        revision: 2,
      });
      expect(other.getSnapshot()).toMatchObject({
        sheetId: "b",
        mode: "navigate",
        revision: 2,
        draft: "",
      });
      expect(other.getSnapshot().error).toMatch(/sheet.*removed/i);
      p.redo();
      expect(p.getSnapshot()).toMatchObject({
        sheetId,
        selection: parseAddress("A1"),
        revision: 3,
      });
      expect(other.getSnapshot().sheetId).toBe("b");
      other.activate(sheetId);
      expect(other.getSnapshot()).toMatchObject({
        selection: parseAddress("A1"),
        error: "",
      });
      other.draft("new");
      expect(other.commit()).toBe(true);
      expect(editor.getChangeRevision()).toBe(4);
    } finally {
      errors.mockRestore();
      p.dispose();
      other.dispose();
    }
  },
);

it("forgets an inactive removed sheet's selection band and extent, preserving drafts on live sheets", () => {
  const { editor, p, other, sheetId } = setup();
  p.activate(sheetId);
  p.selectRow(24);
  p.selectRow(29, true);
  p.activate("a");
  other.activate(sheetId);
  other.select(parseAddress("D2"));
  other.extend(parseAddress("E4"));
  other.activate("b");
  other.draft("retain me");
  editor.undo();
  editor.redo();
  expect(other.getSnapshot()).toMatchObject({
    sheetId: "b",
    mode: "edit",
    draft: "retain me",
  });
  expect(p.getSnapshot().sheetId).toBe("a");
  for (const view of [p, other]) {
    view.activate(sheetId);
    expect(view.getSnapshot()).toMatchObject({
      selection: parseAddress("A1"),
      extent: parseAddress("A1"),
      wholeRows: false,
      wholeColumns: false,
    });
    view.dispose();
  }
});

it("rejects a removed activation even inside a feed callback, before presenter notification", () => {
  const { editor, p, other, sheetId } = setup();
  const errors = vi.spyOn(console, "error").mockImplementation(() => {});
  try {
    let result: unknown;
    editor.subscribeChanges((delta) => {
      if (delta.sheet?.action === "remove") {
        try {
          p.activate(sheetId);
        } catch (error) {
          result = error;
        }
      }
    });
    editor.undo();
    expect(result).toBeInstanceOf(Error);
    expect(String(result)).toMatch(/Unknown sheet/);
    expect(p.getSnapshot()).toMatchObject({ sheetId: "a", revision: 2 });
    expect(errors).not.toHaveBeenCalled();
  } finally {
    errors.mockRestore();
    p.dispose();
    other.dispose();
  }
});

it("does not override a subscriber draft or later activation during presenter redo", () => {
  const { editor, p, other, sheetId } = setup();
  editor.undo();
  const stop = p.subscribe(() => {
    if (p.getSnapshot().revision === 3 && p.getSnapshot().mode === "navigate")
      p.draft("later");
  });
  p.redo();
  expect(p.getSnapshot()).toMatchObject({
    sheetId: "a",
    mode: "edit",
    draft: "later",
  });
  stop();
  p.cancel();
  editor.undo();
  editor.subscribeChanges((e) => {
    if (e.sheet?.action === "add") {
      p.activate("b");
      p.activate("a");
    }
  });
  p.redo();
  expect(p.getSnapshot().sheetId).toBe("a");
  expect(editor.getWorkbook().sheets[2].id).toBe(sheetId);
  p.dispose();
  other.dispose();
});

it.each(["redo", "replace"])(
  "invalidates even inactive selections before a synchronous %s",
  (kind) => {
    const { editor, p, other, sheetId, sheets } = setup();
    editor.subscribeChanges((delta) => {
      if (delta.sheet?.action === "remove") {
        if (kind === "redo") editor.redo();
        else sheets.add(delta.revision);
      }
    });
    p.activate(sheetId);
    p.select(parseAddress("D6"));
    p.draft("underway");
    other.activate(sheetId);
    other.selectRow(9);
    other.activate("a");
    editor.undo();
    expect(p.getSnapshot()).toMatchObject({
      sheetId: "b",
      revision: 3,
      mode: "navigate",
      draft: "",
    });
    expect(p.getSnapshot().error).toMatch(/sheet.*removed/i);
    const active = editor.getWorkbook().sheets[2].id;
    for (const v of [p, other]) {
      v.activate(active);
      expect(v.getSnapshot()).toMatchObject({
        wholeRows: false,
        selection: parseAddress("A1"),
      });
      v.dispose();
    }
  },
);
it.each(["activate", "select"])(
  "respects a listener's explicit %s of the same target",
  (operation) => {
    const { editor, p, other } = setup();
    editor.undo();
    editor.subscribeChanges((e) => {
      if (e.sheet?.action === "add") {
        if (operation === "activate") p.activate("a");
        else p.select(parseAddress("A1"));
      }
    });
    p.redo();
    expect(p.getSnapshot().sheetId).toBe("a");
    p.dispose();
    other.dispose();
  },
);

it("commits a fresh draft created by a change observer during sheet redo", () => {
  const { editor, p, other } = setup();
  editor.undo();
  editor.subscribeChanges((event) => {
    if (event.sheet?.action === "add") p.draft("new");
  });
  p.redo();
  expect(p.getSnapshot()).toMatchObject({
    sheetId: "a",
    mode: "edit",
    draft: "new",
  });
  expect(p.commit()).toBe(true);
  expect(editor.getChangeRevision()).toBe(4);
  p.dispose();
  other.dispose();
});
it.each([
  "redo",
  "reject",
  "wrapped",
  "wrapped-redo",
  "wrapped-reject",
] as const)(
  "delivers ordered changes before releasing a paste through a %s facade",
  (mode) => {
    const { editor, sheetId, p, other } = setup();
    const events: number[] = [];
    const wrapper = {
      ...editor,
      getChangeRevision: mode.startsWith("wrapped")
        ? () => editor.getChangeRevision()
        : editor.getChangeRevision,
      subscribeChanges: mode.startsWith("wrapped-")
        ? editor.subscribeChanges.bind(editor)
        : editor.subscribeChanges,
      cancelPreview(token: symbol) {
        editor.cancelPreview(token);
        if (mode.endsWith("redo")) editor.redo();
        if (mode.endsWith("reject")) throw Error("facade closed");
      },
    };
    const view = createWorkbookPresenter(wrapper);
    view.activate(sheetId);
    expect(view.previewPaste("5\t6")).toBe(true);
    editor.subscribeChanges((e) => events.push(e.revision));
    expect(() => editor.undo()).not.toThrow();
    expect(events).toEqual(mode.endsWith("redo") ? [2, 3] : [2]);
    expect(view.getSnapshot()).toMatchObject({
      sheetId: "b",
      mode: "navigate",
      revision: editor.getChangeRevision(),
    });
    expect(view.getSnapshot().error).toMatch(/sheet.*removed/i);
    view.dispose();
    p.dispose();
    other.dispose();
  },
);

it("does not replay a queued removal over state created after a nested undo and redo", () => {
  const { editor, p, other, sheets } = setup();
  editor.subscribeChanges((event) => {
    if (event.revision !== 2 || !event.sheet) return;
    editor.undo();
    editor.redo();
    p.activate(event.sheet.id);
    p.draft("entered after redo");
    other.activate(event.sheet.id);
    other.selectRow(9);
    other.activate("a");
  });
  const { sheetId } = sheets.add(1);
  expect(p.getSnapshot()).toMatchObject({
    sheetId,
    revision: 4,
    draft: "entered after redo",
    mode: "edit",
  });
  other.activate(sheetId);
  expect(other.getSnapshot()).toMatchObject({
    wholeRows: true,
    selection: { row: 9 },
  });
  expect(p.commit()).toBe(true);
  p.dispose();
  other.dispose();
});

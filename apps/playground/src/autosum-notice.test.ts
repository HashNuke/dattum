import { expect, it, vi } from "vitest";
import {
  createFeedback,
  createWorksheetMenus,
  sheetCommand,
  parseAddress,
} from "@dattam/core";
import { createWorksheetToolbar } from "@dattam/dom";
import { createWorkspace } from "./workspace";
import { sheetMenus } from "./sheet-menus";

function fixture() {
  const desk = createWorkspace();
  const { active: doc, documents } = desk.getSnapshot();
  if (doc.origin !== "authored") throw Error("Expected Sales");
  const { presenter: p } = doc;
  const notify = vi.fn();
  const feedback = createFeedback({ notify });
  const { signal } = new AbortController();
  const noop = () => {};
  const options = sheetMenus(
    signal,
    createWorksheetToolbar(),
    desk,
    doc,
    documents,
    noop,
    feedback,
    sheetCommand(doc.sheets, p),
    noop,
    noop,
    noop,
  );
  const menus = createWorksheetMenus(p, {}, options);
  return {
    p,
    editor: doc.editor,
    menus,
    notify,
    dispose() {
      menus.dispose();
      feedback.dispose();
      desk.dispose();
    },
  };
}

it.each(["bar", "ribbon"] as const)(
  "sends one AutoSum warning from the %s to the workbook notice",
  async (origin) => {
    const { p, menus, notify, dispose } = fixture();
    try {
      p.select(parseAddress("C2"));
      const before = p.getSnapshot();
      await menus.run("autoSum", origin);
      expect(notify).toHaveBeenCalledTimes(1);
      expect(notify).toHaveBeenCalledWith({
        severity: "warning",
        summary: expect.stringMatching(/C2.*empty/i),
      });
      expect(p.getSnapshot()).toBe(before);
    } finally {
      dispose();
    }
  },
);

it("shows a real write failure as an error and recovers on a subsequent command", async () => {
  const { p, editor, menus, notify, dispose } = fixture();
  try {
    p.select(parseAddress("C10"));
    const stop = editor.registerValidator(() => {
      throw Error("This cell is protected.");
    });
    await menus.run("autoSum", "ribbon");
    expect(notify).toHaveBeenCalledExactlyOnceWith({
      severity: "error",
      summary: "This cell is protected.",
    });
    expect(editor.getChangeRevision()).toBe(0);
    stop();
    await menus.run("autoSum", "bar");
    expect(editor.getChangeRevision()).toBe(1);
    expect(notify).toHaveBeenCalledTimes(1);
  } finally {
    dispose();
  }
});

it("treats a nonstandard severity or a getter on an exception as an error", async () => {
  const { p, editor, menus, notify, dispose } = fixture();
  try {
    p.select(parseAddress("C10"));
    for (const severity of [
      { value: "hint" },
      {
        get() {
          throw Error("unreadable");
        },
      },
    ]) {
      const stop = editor.registerValidator(() => {
        throw Object.defineProperty(
          Error("Validation failed"),
          "severity",
          severity,
        );
      });
      await menus.run("autoSum", "bar");
      stop();
      expect(notify).toHaveBeenLastCalledWith({
        severity: "error",
        summary: "Validation failed",
      });
    }
    expect(notify).toHaveBeenCalledTimes(2);
  } finally {
    dispose();
  }
});

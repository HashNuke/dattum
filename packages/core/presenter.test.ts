import { it, expect, vi } from "vitest";
import {
  createSpreadsheet,
  createDataGrid,
  createGridPresenter,
  SET_CELL_COMMAND,
  readCell,
  SORT_COMMAND,
} from "./src/index";
it("keeps stable snapshots through no-ops and publishes view-only drafts", () => {
  const editor = createSpreadsheet({ rows: 2, columns: 2 });
  const view = createGridPresenter(editor);
  const changed = vi.fn();
  const off = view.subscribe(changed);
  const a = view.getSnapshot();
  expect(view.send({ type: "navigate", direction: "left" })).toBe(false);
  expect(view.getSnapshot()).toBe(a);
  expect(changed).not.toHaveBeenCalled();
  view.send({ type: "navigate", direction: "right" });
  const selected = view.getSnapshot();
  expect(selected.display).toBe(a.display);
  expect(selected.focus?.kind).toBe("cell");
  const publish = vi.fn();
  editor.subscribe(publish);
  view.send({ type: "beginEdit" });
  view.send({ type: "changeDraft", text: "Tea" });
  expect(view.getSnapshot().draft?.text).toBe("Tea");
  expect(publish).not.toHaveBeenCalled();
  view.send({ type: "commit" });
  expect(publish).toHaveBeenCalledTimes(1);
  expect(view.getSnapshot().display.read({ row: 0, column: 1 })).toBe("Tea");
  expect(view.getSnapshot().headers).toBe(a.headers);
  expect(selected.display.read({ row: 0, column: 1 })).toBe("");
  off();
  view.dispose();
  view.dispose();
  expect(view.send({ type: "beginEdit" })).toBe(false);
});
it("tracks the draft record across a sort and guards simultaneous views", () => {
  const editor = createDataGrid({
    columns: [{ field: "name", title: "Name" }],
    rows: [
      { id: "1", name: "Tea" },
      { id: "2", name: "Coffee" },
    ],
  });
  const a = createGridPresenter(editor),
    b = createGridPresenter(editor);
  a.send({ type: "beginEdit", text: "Mint" });
  b.send({ type: "beginEdit", text: "Other" });
  const focus = a.getSnapshot().focus;
  b.send({ type: "sort", field: "name" });
  expect(a.getSnapshot().focus).toBe(focus);
  expect(a.getSnapshot().draft?.position.row).toBe(1);
  expect(a.getSnapshot().sort).toEqual({ field: "name", descending: false });
  expect(a.send({ type: "commit" })).toBe(true);
  expect(b.send({ type: "commit" })).toBe(false);
  expect(b.getSnapshot().draft?.error).toBe("conflict");
  expect(readCell(editor.getState(), { row: 1, column: 0 })).toBe("Mint");
  b.send({ type: "cancel" });
  editor.dispatchCommand(SORT_COMMAND, { field: "name", descending: true });
  expect(a.getSnapshot().sort?.descending).toBe(true);
});
it("skips unchanged writes, keeps rejected drafts and doesn't request focus on blur", () => {
  const editor = createSpreadsheet();
  const intercept = vi.fn(() => true);
  editor.registerCommand(SET_CELL_COMMAND, intercept);
  const view = createGridPresenter(editor);
  view.send({ type: "beginEdit" });
  expect(view.send({ type: "commit" })).toBe(true);
  expect(intercept).not.toHaveBeenCalled();
  view.send({ type: "beginEdit", text: "ab" });
  const focus = view.getSnapshot().focus;
  expect(view.send({ type: "commit", blur: true })).toBe(false);
  expect(view.getSnapshot().focus).toBe(focus);
  expect(view.getSnapshot().draft?.error).toBe("rejected");
  view.send({ type: "cancel" });
  expect(view.getSnapshot().draft).toBeNull();
  expect(intercept).toHaveBeenCalledOnce();
});
it("checks the live value when an earlier subscriber tries to commit", () => {
  const editor = createSpreadsheet();
  const off = editor.subscribe(() => {
    off();
    view.send({ type: "commit" });
  });
  const view = createGridPresenter(editor);
  view.send({ type: "beginEdit", text: "local" });
  editor.dispatchCommand(SET_CELL_COMMAND, {
    row: 0,
    column: 0,
    value: "concurrent",
  });
  expect(view.getSnapshot().draft?.error).toBe("conflict");
  expect(view.getSnapshot().display.read({ row: 0, column: 0 })).toBe(
    "concurrent",
  );
});

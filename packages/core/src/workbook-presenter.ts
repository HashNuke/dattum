import type { Cell } from "./index.js";
import { readStoredCell } from "./workbook.js";
import { parseCellEdit, type WorkbookEditor } from "./transactions.js";

/**
 * Share worksheet selection, draft validation and undo controls across views.
 * Switching sheets or selecting another cell discards an uncommitted draft.
 * Dispose when the host releases the workbook.
 */
export function createWorkbookPresenter(editor: WorkbookEditor) {
  let disposed = false;
  function active() {
    if (disposed) throw Error("Presenter disposed");
  }
  let sheetId = editor.getWorkbook().sheets[0].id;
  const positions = new Map<string, Cell>();
  const listeners = new Set<() => void>();
  let draft: { base: number; text: string } | undefined;
  let error = "";
  function snapshot() {
    const book = editor.getWorkbook();
    const sheet = book.sheets.find((s) => s.id === sheetId)!;
    const selection =
      positions.get(sheetId) ?? Object.freeze({ row: 0, column: 0 });
    const value = readStoredCell(sheet, selection);
    const cached =
      typeof value === "object" &&
      "formula" in value &&
      value.cached !== undefined;
    const readOnly = typeof value === "object";
    return Object.freeze({
      sheetId,
      selection,
      book,
      revision: book.revision,
      canUndo: editor.canUndo(),
      readOnly,
      cacheStatus: cached
        ? book.revision
          ? "stale"
          : "unverified"
        : undefined,
      draft: draft?.text ?? (readOnly ? "" : String(value ?? "")),
      dirty: !!draft,
      error,
    });
  }
  let state = snapshot();
  function refresh() {
    state = snapshot();
    for (const listener of listeners) listener();
  }
  const stop = editor.subscribe(refresh);
  function cancel() {
    active();
    draft = undefined;
    error = "";
    refresh();
  }
  return {
    /** Read the current display state. */
    getSnapshot: () => state,
    /** Listen until unsubscribe or disposal. */
    subscribe(listener: () => void) {
      active();
      listeners.add(listener);
      return () => {
        listeners.delete(listener);
      };
    },
    /** Return to a sheet and restore its last selection. */
    activate(id: string) {
      active();
      if (id === sheetId) return;
      if (!state.book.sheets.some((s) => s.id === id))
        throw Error("Unknown sheet");
      sheetId = id;
      cancel();
    },
    /** Select a valid position on the active worksheet. */
    select(position: Cell) {
      active();
      readStoredCell(
        state.book.sheets.find((s) => s.id === sheetId)!,
        position,
      );
      if (
        position.row === state.selection.row &&
        position.column === state.selection.column
      )
        return;
      positions.set(
        sheetId,
        Object.freeze({ row: position.row, column: position.column }),
      );
      cancel();
    },
    /** Replace the draft while retaining the original revision for conflict checks. */
    draft(text: string) {
      active();
      if (state.readOnly) return;
      draft = { base: draft?.base ?? state.revision, text };
      error = "";
      refresh();
    },
    /** Apply a pending edit. On rejection the draft and reason remain available. */
    commit() {
      active();
      if (!draft) return !state.readOnly;
      const pending = draft;
      try {
        const sheet = state.book.sheets.find((s) => s.id === sheetId)!;
        const value = parseCellEdit(
          readStoredCell(sheet, state.selection),
          pending.text,
        );
        draft = undefined;
        error = "";
        const revision = editor.apply(pending.base, [
          { sheetId, ...state.selection, value },
        ]);
        if (revision === pending.base) refresh();
        return true;
      } catch (reason) {
        draft = pending;
        error = reason instanceof Error ? reason.message : "Edit failed";
        refresh();
        return false;
      }
    },
    /** Revert to the stored value. */
    cancel,
    /** Undo the last committed edit and discard the current draft. */
    undo() {
      active();
      draft = undefined;
      error = "";
      if (!editor.undo()) refresh();
    },
    /** Detach the editor subscription and clear listeners. */
    dispose() {
      disposed = true;
      stop();
      listeners.clear();
    },
  };
}
/** Browser-free workbook controller for the host's current session. */
export type WorkbookPresenter = ReturnType<typeof createWorkbookPresenter>;

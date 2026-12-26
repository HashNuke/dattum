import type { Cell } from "./index.js";
import { readStoredCell } from "./workbook.js";
import { parseCellEdit, type WorkbookEditor } from "./transactions.js";

import { previewPaste, rectangle } from "./paste.js";
import type { TransactionPreview } from "./proposals.js";

let nextPaste = 0;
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
  const extents = new Map<string, Cell>();
  let proposal: Extract<TransactionPreview, { ok: true }> | undefined;
  function discard() {
    if (proposal) editor.cancelPreview(proposal.previewId);
    proposal = undefined;
  }
  function snapshot() {
    const extent = extents.get(sheetId);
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
      extent: extent ?? selection,
      range: rectangle(selection, extent ?? selection),
      paste: proposal?.changes,
      mode: proposal
        ? ("review" as const)
        : draft
          ? ("edit" as const)
          : ("navigate" as const),
      canRedo: editor.canRedo(),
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
  function history(direction: "undo" | "redo") {
    active();
    if (proposal) return;
    draft = undefined;
    error = "";
    try {
      if (!editor[direction]()) refresh();
    } catch (e) {
      error = e instanceof Error ? e.message : "History blocked";
      refresh();
    }
  }
  function cancel() {
    discard();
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
        !extents.has(sheetId) &&
        position.row === state.selection.row &&
        position.column === state.selection.column
      )
        return;
      extents.delete(sheetId);
      positions.set(
        sheetId,
        Object.freeze({ row: position.row, column: position.column }),
      );
      cancel();
    },
    /** Extend from the selection anchor, leaving a draft or review behind. */
    extend(position: Cell) {
      active();
      readStoredCell(
        state.book.sheets.find((s) => s.id === sheetId)!,
        position,
      );
      extents.set(
        sheetId,
        Object.freeze({ row: position.row, column: position.column }),
      );
      cancel();
    },
    /** Preview a plain TSV paste. Resolve pending drafts before pasting. */
    previewPaste(text: string) {
      active();
      if (draft || proposal) return false;
      const result = previewPaste(editor, {
        sheetId,
        anchor: state.selection,
        extent: state.extent,
        text,
        transactionId: "dattam:paste:" + ++nextPaste,
      });
      proposal = result.ok ? result : undefined;
      error = result.ok ? "" : result.error.message;
      refresh();
      return result.ok;
    },
    /** Apply exactly the proposed edit, refusing stale previews. */
    confirmPaste() {
      active();
      if (!proposal) return false;
      const token = proposal.previewId;
      proposal = undefined;
      const revision = state.revision;
      try {
        const receipt = editor.commit(token);
        if (revision === receipt.revision) refresh();
        return true;
      } catch (e) {
        editor.cancelPreview(token);
        error = e instanceof Error ? e.message : "Paste failed";
        refresh();
        return false;
      }
    },
    /** Replace the draft while retaining the original revision for conflict checks. */
    draft(text: string) {
      active();
      if (state.readOnly || proposal) return;
      draft = { base: draft?.base ?? state.revision, text };
      error = "";
      refresh();
    },
    /** Apply a pending edit. On rejection the draft and reason remain available. */
    commit() {
      active();
      if (proposal) return false;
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
      history("undo");
    },
    /** Restore the latest undone batch unless reviewing a paste. */
    redo() {
      history("redo");
    },
    /** Detach the editor subscription and clear listeners. */
    dispose() {
      discard();
      disposed = true;
      stop();
      listeners.clear();
    },
  };
}
/** Browser-free workbook controller for the host's current session. */
export type WorkbookPresenter = ReturnType<typeof createWorkbookPresenter>;

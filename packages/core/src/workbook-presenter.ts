import type { ActiveDrafts } from "./name-box.js";
import type { WorksheetDestination } from "./destination.js";
import type { SheetDelta } from "./changes.js";
import { sheetViews } from "./sheet-creation.js";
import { sameCell, coversArea } from "./geometry.js";
import { tableAt } from "./tables.js";
import { entryPermission, type WorkbookEntry } from "./authored.js";
import type { Calculation } from "./calculation.js";
import type { Formats } from "./styles.js";
import { expandRange, mergeAt, columnWidthAt } from "./layout.js";
import { localFormats, writable } from "./formatters.js";
import { selectionBand } from "./selection.js";
import { address, columnName, type Cell } from "./index.js";
import {
  checkPosition,
  isVisible,
  visibleSheetById,
  readStoredCell,
} from "./workbook.js";
import { parseCellEdit, type WorkbookEditor } from "./transactions.js";

import { previewPaste, rectangle } from "./paste.js";
import type { TransactionPreview } from "./proposals.js";

import { projectWorksheet, type WorksheetWindow } from "./worksheet.js";
// Only populated while an optional name box holds an active draft.
export const addressDrafts = new WeakMap<object, ActiveDrafts>();
let nextPaste = 0;

function bottomRight(
  cell: Cell,
  range: Pick<WorksheetWindow, "rows" | "columns">,
) {
  return {
    row: cell.row + range.rows - 1,
    column: cell.column + range.columns - 1,
  };
}

/** Format the visible selection including intersecting merges. Whole headers
 * use column or row labels. A reversed selection keeps its direction even
 * though the label always starts at the top left.
 * @example const label = selectionAddress(presenter.getSnapshot());
 */
export function selectionAddress(
  state: Readonly<{
    formatRange: WorksheetWindow;
    wholeRows: boolean;
    wholeColumns: boolean;
  }>,
) {
  const range = state.formatRange;
  const end = bottomRight(range, range);
  return state.wholeRows
    ? range.row + 1 + ":" + (end.row + 1)
    : state.wholeColumns
      ? columnName(range.column) + ":" + columnName(end.column)
      : sameCell(range, end)
        ? address(range)
        : address(range) + ":" + address(end);
}
/** Optional capabilities for one worksheet view. Ordinary presenters keep imported caches and literal entry. */
export type WorkbookPresenterOptions = Readonly<{
  /** Opt into the local typed entry capability belonging to this authored editor. */
  entry?: WorkbookEntry;
  /** For trusted workbooks only. Pass createCalculation to display live results and copy calculated scalars.
   * The presenter creates and disposes its own calculation. Formula source remains protected on copy. */
  calculate?: (editor: WorkbookEditor) => Calculation;
}>;
/**
 * Share worksheet selection, draft validation and undo controls across views.
 * Start on the first visible worksheet. Hidden IDs are unavailable to
 * activation and navigation, even while a draft is open.
 * Switching sheets or selecting another cell discards an uncommitted draft.
 * Dispose when the host releases the workbook.
 */
export function createWorkbookPresenter(
  editor: WorkbookEditor,
  options: WorkbookPresenterOptions = {},
) {
  const { entry } = options;
  const grant = entry && entryPermission(editor, entry);
  const formulas = grant?.formulas;
  if (formulas && options.calculate !== undefined)
    throw Error("Formula entry owns its calculation");
  const paste = entry ?? editor;
  const calculation = formulas?.calculate() ?? options.calculate?.(editor);
  let disposed = false;
  let showFormulas = false;
  let submitting: number | undefined;
  const formats = localFormats(editor, refresh);
  function active() {
    writable(editor);
    if (disposed) throw Error("Presenter disposed");
    // Prevent a validator from moving the target of a failed draft. A
    // successful publication may already be notifying the next revision.
    if (submitting !== undefined && submitting === editor.getChangeRevision())
      throw Error("Edit in progress");
  }
  let visit = 0;
  let intent = 0;
  let sheetId = editor.getWorkbook().sheets.find(isVisible)!.id;
  const listeners = new Set<() => void>();
  let draft: { base: number; text: string; formula: boolean } | undefined;
  let error = "";
  // Keep the logical band separate from the on-screen focus. Moving a row
  // selection must never jump to XFD or make the grid enumerate hidden cells.
  type Axis = "row" | "column";
  // Keep the entire cursor together when switching, jumping or forgetting
  // a worksheet. A single cell has no extent, preserving edits on reselection.
  type Cursor = {
    anchor: Cell;
    extent?: Cell;
    header?: {
      axis: Axis;
      band: ReturnType<typeof selectionBand>;
      focus: Cell;
    };
  };
  const cursors = new Map<string, Cursor>();
  function cursor() {
    return cursors.get(sheetId);
  }
  const split = (axis: Axis) =>
    "Select all " + axis + "s of the merged cell together";
  let proposal: Extract<TransactionPreview, { ok: true }> | undefined;
  function discard() {
    if (proposal) paste.cancelPreview(proposal.previewId);
    proposal = undefined;
  }
  function snapshot() {
    let book = editor.getWorkbook(),
      sheet = visibleSheetById(book, sheetId);
    // A facade wrapping both observable handles cannot be enrolled in
    // the private sheet observer. Re-read after its cleanup, which can
    // throw or publish a newer revision synchronously.
    if (!sheet) {
      forget(sheetId, book.sheets.length)?.();
      book = editor.getWorkbook();
      sheet = visibleSheetById(book, sheetId)!;
    }
    const anchor = (at: Cell) => {
      const m = mergeAt(book, { ...at, sheetId });
      return m ? Object.freeze({ row: m.row, column: m.column }) : at;
    };
    const previous = cursor();
    const selection = anchor(
      previous?.anchor ?? Object.freeze({ row: 0, column: 0 }),
    );
    let extent = previous?.extent && anchor(previous.extent);
    let header = previous?.header;
    // A reference to either end of a merge can resolve to its one anchor.
    // Header spans still need their logical extent even on one visible cell.
    if (!header && extent && sameCell(selection, extent)) extent = undefined;
    let band = header?.band ?? selectionBand(selection, extent);
    let range = rectangle(band.anchor, band.extent);
    let formatRange = expandRange(book, sheetId, range);
    if (header && formatRange !== range) {
      // An external layout edit or undo may have introduced a merge across the boundary.
      band = selectionBand(selection, extent);
      range = rectangle(band.anchor, band.extent);
      formatRange = expandRange(book, sheetId, range);
      error = split(header.axis);
      header = undefined;
    }
    const whole = header?.axis;
    cursors.set(sheetId, { anchor: selection, extent, header });

    const value = readStoredCell(sheet, selection);
    const formula = typeof value === "object" && "formula" in value;
    const cached = !calculation && formula && value.cached !== undefined;
    // A held projection must never pair an old formula with a new result.
    const calculated: Calculation["read"] | undefined = calculation
      ? ({ sheetId, row, column }) => {
          function check() {
            if (disposed) throw Error("Presenter disposed");
            if (book !== editor.getWorkbook()) throw Error("Stale calculation");
          }
          check();
          const result = calculation.read({ sheetId, row, column });
          check();
          return result;
        }
      : undefined;
    const editFormula =
      !!formulas &&
      formula &&
      value.cached === undefined &&
      !tableAt(book, sheetId, selection);
    const readOnly = !!whole || (typeof value === "object" && !editFormula);
    return Object.freeze({
      sheetId,
      format: formats.format,
      /** Read the live scalar for a trusted formula at this revision. Throws on stale reads or disposal. */
      calculated: calculated,
      /** This view has a trusted entry capability for direct cell commands. */
      canEditCells: !!grant,
      /** A trusted authored entry permits explicit formula drafts. */
      canEditFormulas: !!formulas,
      /** Show source in this view without changing clipboard data. */
      showFormulas,
      /** Whether the pending draft or selected editable value is formula source. */
      formulaDraft: draft?.formula ?? (editFormula && !whole),
      selection,
      extent: extent ?? selection,
      /** True for a whole-column selection. Use range for the target and extent for focus. */
      wholeColumns: whole === "column",
      /** True for a whole-row selection. The range spans all 16,384 logical columns. */
      wholeRows: whole === "row",
      band,
      range,
      formatRange,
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
      multiline: entry
        ? !readOnly
        : value === undefined || typeof value === "string",
      cacheStatus: cached
        ? book.revision
          ? "stale"
          : "unverified"
        : undefined,
      draft:
        draft?.text ??
        (whole
          ? ""
          : calculated && formula
            ? "=" + value.formula
            : typeof value === "object"
              ? ""
              : entry
                ? entry.serialize(value)
                : String(value ?? "")),
      dirty: !!draft,
      error,
    });
  }
  let state = snapshot();
  // Private sheet reconciliation can happen before a normal notification.
  // Expire drafts here so a nested undo/redo cannot bring one back.
  function update() {
    state = snapshot();
    addressDrafts.get(guardSelection)?.update(state);
    return state;
  }
  function refresh(interactive = true) {
    // A passive publication changes snapshot identity too. Keep explicit
    // view requests distinct so later choices beat automatic navigation.
    if (interactive) intent++;
    const published = update();
    // A view observer cannot undo publication or skip later observers.
    for (const listener of listeners) {
      try {
        listener();
      } catch (error) {
        console.error("Worksheet subscription failed", error);
      }
    }
    return published;
  }
  function forget(id: string, index: number) {
    cursors.delete(id);
    if (sheetId === id) {
      visit++;
      const siblings = editor.getWorkbook().sheets;
      // Sheet deltas use physical indices. Skip hidden neighbors while
      // restoring the nearest previous tab, then look forward if needed.
      sheetId = (
        siblings.slice(0, index).reverse().find(isVisible) ??
        siblings.slice(index).find(isVisible)!
      ).id;
      error =
        draft || proposal
          ? "This sheet was removed. Its pending edit was cancelled."
          : "";
      draft = undefined;
      const stale = proposal;
      proposal = undefined;
      if (stale)
        return () => {
          try {
            paste.cancelPreview(stale.previewId);
          } catch {
            // The edit target is gone, even if the host is already closed.
          }
        };
    }
  }
  function reconcile(delta: SheetDelta) {
    const cleanup =
      delta.action === "remove" ? forget(delta.id, delta.index) : undefined;
    update();
    return cleanup;
  }
  const stop = editor.subscribe(() => refresh(false));
  const views =
    sheetViews.get(editor.getChangeRevision) ??
    sheetViews.get(editor.subscribeChanges);
  views?.add(reconcile);
  function history(direction: "undo" | "redo") {
    active();
    if (proposal) return;
    draft = undefined;
    error = "";
    try {
      const before = state,
        request = ++intent;
      if (!editor[direction]()) refresh();
      else if (
        !disposed &&
        intent === request &&
        state.revision === before.revision + 1 &&
        state.book.sheets.length > before.book.sheets.length
      )
        activate(state.book.sheets.at(-1)!.id);
    } catch (e) {
      error = e instanceof Error ? e.message : "History blocked";
      refresh();
    }
  }
  function switchTo(id: string) {
    active();
    // Change-feed callbacks can run before the normal view subscription.
    if (!visibleSheetById(editor.getWorkbook(), id))
      throw Error("Unknown sheet");
    intent++;
    if (id !== sheetId) {
      visit++;
      sheetId = id;
      return true;
    }
  }
  function activate(id: string) {
    if (switchTo(id)) cancel();
  }
  function cancel() {
    discard();
    active();
    draft = undefined;
    error = "";
    refresh();
  }
  function replaceDraft(text: string, intent?: "formula") {
    active();
    if (state.readOnly || proposal) return;
    const formula = intent === "formula";
    if (formula && (!formulas || !text.startsWith("=")))
      throw Error("Invalid formula intent");
    draft = { base: draft?.base ?? state.revision, text, formula };
    error = "";
    refresh();
  }
  function selectAxis(axis: Axis, index: number, extend: boolean) {
    active();
    if (state.mode !== "navigate") return false;
    const row = axis === "row";
    const prior = cursor()?.header;
    // A merge may temporarily anchor the visible cell at its top left.
    // Keep moving along the original line once we pass that merge.
    const focus = prior?.axis === axis ? prior.focus : state.extent;
    const end = { ...focus, [axis]: index };
    checkPosition(end);
    // The other axis's logical anchor is zero. Start fresh on a switch.
    const first =
      extend && (!prior || prior.axis === axis)
        ? state.band.anchor[axis]
        : index;
    const band = row
      ? selectionBand({ row: first, column: 0 }, { row: index, column: 16383 })
      : selectionBand(
          { row: 0, column: first },
          { row: 1048575, column: index },
        );
    const area = rectangle(band.anchor, band.extent);
    if (expandRange(state.book, sheetId, area) !== area) {
      error = split(axis);
      refresh();
      return false;
    }
    cursors.set(sheetId, {
      anchor: Object.freeze({ ...end, [axis]: first }),
      extent: Object.freeze(end),
      header: { axis, band, focus },
    });
    cancel();
    return true;
  }
  function guardSelection(expected: typeof state) {
    active();
    if (
      expected !== state ||
      state.mode !== "navigate" ||
      editor.getWorkbook() !== state.book
    )
      throw Error("Selection changed");
  }
  function point(position: Cell) {
    const before = state;
    const { row, column } = position;
    active();
    if (before !== state) throw Error("Selection changed");
    const value = Object.freeze({ row, column });
    checkPosition(value);
    return value;
  }
  const presenter = {
    /** True after the presenter has released its editor and observers. */
    isDisposed: () => disposed,
    /** Make a separate text input adapter for each trusted editing surface.
     * Absent without formula permission. Drop the adapter on unmount. */
    createFormulaInput:
      formulas &&
      (() =>
        formulas.input(
          () => ({
            token: draft,
            text: state.draft,
            formula: state.formulaDraft,
          }),
          replaceDraft,
        )),
    formatters: formats.api,
    /** Project a bounded worksheet following the moving end of the range. */
    project(
      rows: number,
      columns: number,
      origin: Cell = { row: 0, column: 0 },
    ) {
      active();
      // Project from a single snapshot. A host formatter or calculation
      // may synchronously move the presenter while we read the cells.
      const frame = state;
      const { sheetId, extent, formatRange: range, book, mode } = frame;
      // Fit the complete range on each axis when possible. For an
      // oversized range or header, follow only the moving endpoint.
      function offset(
        origin: number,
        start: number,
        span: number,
        focus: number,
        count: number,
      ) {
        if (span > count) {
          span = 1;
          start = focus;
        }
        return Math.max(0, Math.min(origin, start), start + span - count);
      }
      const window = {
        row: offset(origin.row, range.row, range.rows, extent.row, rows),
        column: offset(
          origin.column,
          range.column,
          range.columns,
          extent.column,
          columns,
        ),
        rows,
        columns,
      };
      const sheet = projectWorksheet(
        book,
        sheetId,
        frame.selection,
        window,
        frame.format,
        frame.calculated,
        frame.showFormulas,
      );
      const visualBand =
        range === frame.range
          ? frame.band
          : selectionBand(range, bottomRight(range, range));
      return {
        ...sheet,
        widths: sheet.headers.map((_, i) =>
          columnWidthAt(book, sheetId, window.column + i),
        ),
        origin: { row: window.row, column: window.column },
        label: selectionAddress(frame),
        actions: {
          undo: frame.canUndo && mode === "navigate",
          redo: frame.canRedo && mode === "navigate",
          edit: !frame.readOnly && mode !== "review",
          apply: mode === "edit",
          confirm: mode === "review",
        },
        rows: sheet.rows.map((r) => ({
          ...r,
          cells: r.cells.map((c) => {
            // An empty edge string is a selected interior cell. Only a
            // missing edge result means this coordinate is outside the band.
            const edges = visualBand.edges(c);
            const selected = edges !== undefined;
            return {
              ...c,
              active: sameCell(c, extent),
              selected,
              edges:
                c.span && selected
                  ? edges.replace(/[br]/g, "") +
                    (visualBand
                      .edges(bottomRight(c, c.span))
                      ?.replace(/[tl]/g, "") ?? "")
                  : edges,
            };
          }),
        })),
      };
    },
    /** Move or extend the active selection within worksheet bounds. Resolve edits first. */
    move(rows: number, columns: number, extend: boolean) {
      active();
      if (state.mode !== "navigate") return;
      const selected = cursor()?.header;
      if (selected && extend) {
        const { axis, band } = selected;
        const row = axis === "row",
          delta = row ? rows : columns;
        if (delta)
          selectAxis(
            axis,
            Math.min(
              row ? 1048575 : 16383,
              Math.max(0, band.extent[axis] + delta),
            ),
            true,
          );
        return;
      }
      const merged = mergeAt(state.book, { sheetId, ...state.extent });
      if (merged && rows > 0) rows += merged.rows - 1;
      if (merged && columns > 0) columns += merged.columns - 1;
      const target = {
        row: Math.min(1048575, Math.max(0, state.extent.row + rows)),
        column: Math.min(16383, Math.max(0, state.extent.column + columns)),
      };
      if (extend) this.extend(target);
      else this.select(target);
    },
    /** Apply one batch of style changes against the exact selection snapshot. */
    formatSelection(expected: ReturnType<typeof snapshot>, ranges: Formats) {
      guardSelection(expected);
      if (!Array.isArray(ranges) || ranges.length > 1024)
        throw Error("Invalid format batch");
      const area = state.formatRange;
      const owned = Array.from(ranges, (r) => {
        const { row, column, rows, columns, sheetId, appearance, code } = r;
        return {
          row,
          column,
          rows,
          columns,
          sheetId,
          code,
          appearance: appearance ? { ...appearance } : appearance,
        };
      });
      guardSelection(expected);
      if (
        owned.some((r) => r.sheetId !== state.sheetId || !coversArea(area, r))
      )
        throw Error("Format outside selection");
      editor.applyFormats(state.revision, owned);
    },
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
    /** Return to a visible sheet and restore its last selection.
     * @throws Error if the sheet is hidden or unknown. The draft stays intact. */
    activate,
    /** Select an entire zero-based column, optionally extending from the anchor.
     * Keeps the focused row in view. Returns false during editing, paste review
     * or when the selection would cut through a merged cell. Escape via cancel().
     */
    selectColumn(column: number, extend = false) {
      return selectAxis("column", column, extend);
    },
    /** Select a zero-based row across all logical columns while preserving the
     * focus column. Set extend to grow from the anchor. A column selection
     * starts a fresh row span. Returns false during editing, paste review or
     * on partial merges. Throws on an invalid row. Use cancel() to leave.
     * @example presenter.selectRow(4) // select row 5
     */
    selectRow(row: number, extend = false) {
      return selectAxis("row", row, extend);
    },
    /** Check that the selected target is still live before a navigation
     * handoff. Throws if the presenter is stale, closed, editing or reviewing.
     * Always pass the same snapshot to navigate after the handoff. */
    assertSelection: guardSelection,
    /** Atomically jump to a resolved cell or range. The moving endpoint
     * receives the focus. A synchronous subscriber can supersede the
     * result, in which case this returns undefined and the host should
     * leave focus and scrolling alone.
     * @throws Error on an invalid target, stale snapshot, draft, pending
     * paste or disposal. No intermediate sheet selection is published.
     * @example
     * const before = presenter.getSnapshot();
     * const target = resolveDestination(before, "Sales!B1:D4");
     * if (target.kind === "range") presenter.navigate(before, target);
     */
    navigate(
      expected: ReturnType<typeof snapshot>,
      {
        sheetId: id,
        anchor,
        extent,
      }: Extract<WorksheetDestination, { kind: "range" }>,
    ) {
      const first = point(anchor),
        last = point(extent);
      // The editor can already hold a newer revision during change delivery.
      // Check after reading both host-owned endpoints, before touching any map.
      guardSelection(expected);
      switchTo(id);
      cursors.set(id, { anchor: first, extent: last });
      error = "";
      const landed = refresh();
      if (!disposed && landed === state) return landed;
    },
    /** Select a valid position on the active worksheet. */
    select(position: Cell) {
      active();
      const at = point(position);
      intent++;
      if (state.selection === state.extent && sameCell(at, state.selection))
        return;
      cursors.set(sheetId, { anchor: at });
      cancel();
    },
    /** Extend from the selection anchor, leaving a draft or review behind. */
    extend(position: Cell) {
      active();
      const at = point(position);
      cursors.set(sheetId, { anchor: state.selection, extent: at });
      cancel();
    },
    /** Preview a plain TSV paste. Resolve pending drafts before pasting. */
    previewPaste(text: string) {
      active();
      if (draft || proposal) return false;
      if (cursor()?.header) {
        error = "Select a cell or a smaller range to paste";
        refresh();
        return false;
      }
      const request = {
        sheetId,
        anchor: state.selection,
        extent: state.extent,
        text,
        transactionId: "dattum:paste:" + ++nextPaste,
      };
      const result = entry
        ? entry.previewPaste(request)
        : previewPaste(editor, request);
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
        const receipt = paste.commit(token);
        if (revision === receipt.revision) refresh();
        return true;
      } catch (e) {
        paste.cancelPreview(token);
        error = e instanceof Error ? e.message : "Paste failed";
        refresh();
        return false;
      }
    },
    /** Replace the draft at its original revision. Explicit formula intent
     * requires a formula-enabled entry and a leading equals sign.
     * Text from an untrusted source must omit this flag. */
    draft: replaceDraft,
    /** Apply a pending edit. On rejection the draft and reason remain available. */
    commit() {
      active();
      if (proposal) return false;
      if (!draft) return !state.readOnly;
      const pending = draft;
      try {
        const at = { sheetId, ...state.selection };
        draft = undefined;
        error = "";
        submitting = state.revision;
        let revision: number;
        const { base, text, formula } = pending;
        if (formula)
          revision = formulas!.entry.applyFormula(base, at, text.slice(1));
        else if (entry) revision = entry.apply(base, at, text);
        else {
          const sheet = visibleSheetById(state.book, sheetId)!;
          const value = parseCellEdit(readStoredCell(sheet, at), text);
          revision = editor.apply(base, [{ ...at, value }]);
        }
        submitting = undefined;
        if (revision === base) refresh();
        return true;
      } catch (reason) {
        submitting = undefined;
        draft = pending;
        error = reason instanceof Error ? reason.message : "Edit failed";
        refresh();
        return false;
      }
    },
    /** Revert to the stored value or leave a whole-row or whole-column selection. */
    cancel() {
      active();
      if (cursor()?.header) cursors.set(sheetId, { anchor: state.selection });
      cancel();
    },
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
      if (disposed) return;
      // Detaching is forbidden during validation. Check both guards before
      // releasing any resources so a rejected close leaves this view usable.
      writable(editor);
      stop();
      views?.delete(reconcile);
      calculation?.dispose();
      formats.dispose();
      discard();
      disposed = true;
      listeners.clear();
    },
  };
  if (grant)
    grant.bind(presenter, {
      entry: entry!,
      calculation,
      closed: presenter.isDisposed,
      visit: () => visit,
      intent: () => intent,
      current() {
        active();
        return state;
      },
      toggle() {
        showFormulas = !showFormulas;
        refresh();
      },
      protect(fn) {
        submitting = state.revision;
        try {
          const result = fn();
          return disposed ? undefined : result;
        } finally {
          submitting = undefined;
        }
      },
    });
  return presenter;
}
/** Browser-free workbook controller for the host's current session. */
export type WorkbookPresenter = ReturnType<typeof createWorkbookPresenter>;

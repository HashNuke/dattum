import { entryPermission } from "./authored.js";
import { cellTarget } from "./cell-tools.js";
import { commitWorksheet, entrySession } from "./formula-session.js";
import { address } from "./index.js";
import { patchLayout, type Merge } from "./layout.js";
import {
  permit,
  scope,
  type ReferencePolicy,
  type referenceActions,
  type Write,
} from "./structural.js";
import { readStoredCell, sheetById, type Workbook } from "./workbook.js";
import type { WorkbookPresenter } from "./workbook-presenter.js";

/** Bounded, revision-specific disclosure for merging a rectangular selection.
 * No cell values or formula source are included. */
export type MergeSummary = Merge &
  Readonly<{
    revision: number;
    sheetName: string;
    /** A1 notation, normalized to the top left and bottom right. */
    range: string;
    /** Address of the only cell whose stored contents survive the operation. */
    owner: string;
    ownerBlank: boolean;
    /** The stored source stays intact. The calculated result may change. */
    ownerFormula: boolean;
    /** Populated interior cells, including zero, false and stored empty strings. */
    removed: number;
    /** Number of formula sources included in removed. */
    removedFormulas: number;
    /** A successful change discards any redo entries. */
    clearsRedo: boolean;
    /** An upper bound based on the retained history before committing. */
    mayExpireUndo: boolean;
  }>;

/** A single-use review. Issuing another review on this presenter invalidates the first. */
export type MergeReview = Readonly<{
  summary: MergeSummary;
  /** Only true accepts. Returns the new revision or undefined on refusal.
   * Stale or expired reviews and disallowed writes throw without changing the book. */
  commit: (confirmed: boolean) => number | undefined;
  /** Invalidate the pending decision. Safe to repeat. */
  cancel: () => void;
}>;

const pending = new WeakMap<WorkbookPresenter, symbol>();

// Retain the rectangle for history, never a presenter, full snapshot or
// array of up to 65,536 individual policy coordinates.
function historyCheck(policy: ReferencePolicy | undefined, area: Merge) {
  return () => {
    if (!policy) return;
    const version = scope(policy);
    for (let row = area.row; row < area.row + area.rows; row++)
      for (
        let column = area.column;
        column < area.column + area.columns;
        column++
      ) {
        const at = { sheetId: area.sheetId, row, column };
        permit(policy, at, "read");
        permit(policy, at, "write");
      }
    if (scope(policy) !== version) throw Error("Policy changed");
  };
}

function prepareMerge(book: Workbook, area: Merge, canRemoveFormulas: boolean) {
  const { sheetId, row, column, rows, columns } = area;
  const sheet = sheetById(book, sheetId)!;
  // Validate exactly one merge against the post-clear geometry. Its owner
  // is never inspected by patchLayout. The empty projection is local to
  // this check and avoids copying or shrinking a large worksheet twice.
  const layout = patchLayout({ ...book, sheets: [{ ...sheet, blocks: {} }] }, [
    area,
  ]);
  const writes: Write[] = [];
  let removedFormulas = 0;
  for (let y = row; y < row + rows; y++)
    for (let x = column; x < column + columns; x++) {
      if (y === row && x === column) continue;
      const value = readStoredCell(sheet, { row: y, column: x });
      if (value === undefined) continue;
      // The internal history validator is allowed to restore protected
      // values. Apply the more restrictive entry rules before reaching it.
      if (typeof value === "object") {
        if (!("formula" in value) || value.cached !== undefined)
          throw Error("The selection contains a protected value.");
        if (!canRemoveFormulas)
          throw Error("Formula editing is required for this merge.");
        removedFormulas++;
      }
      writes.push({ sheetId, row: y, column: x, value: undefined });
    }
  return { writes, layout, removedFormulas };
}

/**
 * Review merging an authored selection of at most 256 rows by 256 columns.
 * Only the top-left value survives. An ordinary editor.applyLayout or
 * unconfigured cellTools command continues to reject occupied interiors.
 * Optional authorization covers the complete rectangle and runs again on
 * commit, undo and redo. Cached formula results, errors and table regions
 * are protected. A host should show the summary before accepting any loss.
 *
 * @example
 * ```ts
 * const review = reviewMerge(presenter);
 * try {
 *   if (review.summary.removed === 0) review.commit(true);
 * } finally {
 *   review.cancel();
 * }
 * ```
 */
export function reviewMerge(
  presenter: WorkbookPresenter,
  policy?: ReferencePolicy,
): MergeReview {
  return reviewSelection(presenter, policy);
}

export function reviewSelection(
  p: WorkbookPresenter,
  policy?: ReferencePolicy,
  closed?: () => boolean,
): MergeReview {
  const before = p.getSnapshot(),
    session = entrySession(p, before);
  const { book, sheetId, revision } = before;
  if (before.wholeColumns || before.wholeRows)
    throw Error("Select a rectangle instead of whole rows or columns.");
  const target = cellTarget(before);
  if (target.rows * target.columns < 2)
    throw Error("Select at least two cells to merge.");
  if (target.rows > 256 || target.columns > 256)
    throw Error("Merge at most 256 rows and 256 columns.");
  const area: Merge = Object.freeze({ kind: "merge", sheetId, ...target });
  const { entry } = session,
    { editor } = entry;
  const grant = entryPermission(editor, entry);
  const [, , protect, validate, publish] = grant.references(
    (...args): Parameters<typeof referenceActions> => args,
  );
  const version = protect(() => scope(policy));
  function check() {
    if (protect(() => scope(policy)) !== version) throw Error("Policy changed");
    if (
      closed?.() ||
      session.closed() ||
      p.getSnapshot() !== before ||
      editor.getWorkbook() !== book
    )
      throw Error("Worksheet changed. Review the range again.");
  }
  const authorize = historyCheck(policy, area);
  function plan() {
    check();
    const { writes, layout, removedFormulas } = protect(() => {
      authorize();
      return prepareMerge(
        book,
        area,
        !!grant.formulas && before.canEditFormulas,
      );
    });
    const batch = validate(revision, writes, undefined, layout);
    check();
    return { batch, removedFormulas };
  }
  function describe(): MergeSummary {
    const { batch, removedFormulas } = plan();
    const sheet = sheetById(book, sheetId)!;
    const kept = readStoredCell(sheet, area);
    const history = editor.history();
    const end = {
      row: area.row + area.rows - 1,
      column: area.column + area.columns - 1,
    };
    return Object.freeze({
      ...area,
      revision,
      sheetName: sheet.name,
      range: address(area) + ":" + address(end),
      owner: address(area),
      ownerBlank: kept === undefined,
      ownerFormula: typeof kept === "object" && "formula" in kept,
      removed: batch.length,
      removedFormulas,
      clearsRedo: history.redo > 0,
      mayExpireUndo:
        history.undo > 0 &&
        (history.undo >= 100 ||
          history.cells + batch.length + (policy ? 1 : 0) > 100000),
    });
  }
  const summary = session.protect(describe);
  if (!summary) throw Error("Worksheet closed");
  const ticket = Symbol();
  pending.set(p, ticket);
  function expired() {
    return pending.get(p) !== ticket;
  }
  function cancel() {
    if (!expired()) pending.delete(p);
  }
  return Object.freeze({
    summary,
    cancel,
    commit(confirmed: boolean) {
      if (expired()) throw Error("Expired merge review");
      try {
        if (confirmed !== true) return;
        entrySession(p, before);
        return commitWorksheet(
          p,
          session,
          before,
          () => {
            const { batch } = plan();
            if (expired()) throw Error("Expired merge review");
            cancel();
            // Values and geometry share one validation result, history entry
            // and notification. No references or coordinates move.
            return publish(batch, false, policy ? 1 : 0, authorize);
          },
          expired,
        );
      } finally {
        cancel();
      }
    },
  });
}

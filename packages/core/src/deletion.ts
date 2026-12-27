import { sheetById } from "./workbook.js";
import { entryPermission } from "./authored.js";
import { cellTarget } from "./cell-tools.js";
import { planDeletion, type DeletionImpact } from "./delete-plan.js";
import type { LineDeletion } from "./delete-references.js";
import { commitWorksheet, entrySession } from "./formula-session.js";
import type { FormulaCell } from "@dattum/formulas";
import {
  scope,
  coordinate,
  permit,
  type ReferencePolicy,
  type referenceActions,
} from "./structural.js";
import type { WorkbookPresenter } from "./workbook-presenter.js";

/** A revision-bound disclosure for the full selected rows or columns.
 * Start is zero-based. Count includes blank lines. */
export type DeletionSummary = DeletionImpact &
  LineDeletion &
  Readonly<{
    sheetName: string;
    revision: number;
    /** False when there is no stored content, geometry or source to change. */
    changed: boolean;
    /** Upper bound. History counts currently include redo entries as well. */
    mayExpireUndo: boolean;
    /** True when a successful change will discard an existing redo stack. */
    clearsRedo: boolean;
  }>;

/** An authenticated, single-use decision. A new review supersedes the
 * previous one for this presenter. Dropping the decision never writes. */
export type DeletionReview = Readonly<{
  summary: DeletionSummary;
  /** Only true authorizes deletion. Return the resulting revision, or
   * undefined for a refusal. A stale selection or changed policy throws. */
  commit: (confirmed: boolean) => number | undefined;
  /** Invalidate an undecided review. Safe to repeat. */
  cancel: () => void;
}>;

const pending = new WeakMap<WorkbookPresenter, symbol>();

// Construct the history hook outside the review closure. Hold only the
// policy and coordinates. Never retain the presenter, snapshot or values.
function historyCheck(
  policy: ReferencePolicy | undefined,
  targets: FormulaCell[],
) {
  return () => {
    const version = scope(policy);
    for (const at of targets) {
      permit(policy, at, "read");
      permit(policy, at, "write");
    }
    if (scope(policy) !== version) throw Error("Policy changed");
  };
}

type Services = Parameters<typeof referenceActions>;

/**
 * Review removing the complete rows or columns touched by a selection.
 * Requires an authored presenter. Show the user the whole extent, data
 * outside their selection and consequences for formulas before accepting.
 * Moving, deleting or rewriting a formula also requires formula entry.
 *
 * The selection, document, policy and permission checks run again before
 * publication. Review and commit are synchronous. Each is limited to 500,000
 * unique writes. Use cancel when closing a review without a decision.
 * @example
 * ```ts
 * const review = reviewDeletion(presenter, "row");
 * try {
 *   if (review.summary.changed) review.commit(await askUser(review.summary));
 * } finally {
 *   review.cancel();
 * }
 * ```
 */
export function reviewDeletion(
  p: WorkbookPresenter,
  axis: LineDeletion["axis"],
  policy?: ReferencePolicy,
): DeletionReview {
  return reviewLines(p, axis, policy);
}

export function reviewLines(
  p: WorkbookPresenter,
  axis: LineDeletion["axis"],
  policy?: ReferencePolicy,
  closed?: () => boolean,
): DeletionReview {
  const before = p.getSnapshot(),
    session = entrySession(p, before);
  if (axis !== "row" && axis !== "column")
    throw Error("Unknown deletion axis.");
  if (axis === "row" ? before.wholeColumns : before.wholeRows)
    throw Error("Select " + axis + "s or a range of cells.");
  const selection = cellTarget(before);
  const { book, sheetId, revision } = before;
  const lines = {
    sheetId,
    axis,
    start: selection[axis],
    count: axis === "row" ? selection.rows : selection.columns,
  };
  const { entry } = session,
    { editor } = entry;
  const [, , protect, validate, publish] = entryPermission(
    editor,
    entry,
  ).references((...args): Services => args);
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
  function plan() {
    check();
    const result = protect(() =>
      planDeletion(book, lines, selection, before.canEditFormulas, policy),
    );
    const changes = validate(
      revision,
      result.writes,
      result.formats,
      result.layout,
    );
    check();
    return { ...result, changes };
  }
  function describe(): DeletionSummary {
    const { changes, writes, impact, formats, layout } = plan();
    const changed = !!(changes.length || formats || layout);
    const history = editor.history();
    const cost = changes.length + (policy ? writes.length : 0);
    return Object.freeze({
      ...lines,
      ...impact,
      sheetName: sheetById(book, sheetId)!.name,
      revision,
      changed,
      clearsRedo: changed && history.redo > 0,
      mayExpireUndo:
        changed &&
        history.undo > 0 &&
        (history.undo >= 100 || history.cells + cost > 100000),
    });
  }
  // Keep the large write buffers out of the callback retained across an
  // asynchronous confirmation. Rebuild them with current permissions.
  const summary = session.protect(describe);
  if (!summary) throw Error("Worksheet closed");
  const ticket = Symbol();
  pending.set(p, ticket);
  const expired = () => pending.get(p) !== ticket;
  function cancel() {
    if (!expired()) pending.delete(p);
  }
  return Object.freeze({
    summary,
    cancel,
    commit(confirmed: boolean) {
      if (expired()) throw Error("Expired deletion review");
      try {
        if (confirmed !== true) return;
        entrySession(p, before);
        return commitWorksheet(
          p,
          session,
          before,
          () => {
            const { changes, writes } = plan();
            if (expired()) throw Error("Expired deletion review");
            const affected = policy ? writes.map(coordinate) : [];
            cancel();
            return publish(
              changes,
              true,
              affected.length,
              historyCheck(policy, affected),
            );
          },
          expired,
        );
      } finally {
        cancel();
      }
    },
  });
}

import type { MenuCommand } from "./menus.js";
import type { Feedback } from "./feedback.js";
import type { Deadlines } from "./deadlines.js";
import { reviewSelection, type MergeSummary } from "./merge.js";
import { entrySession } from "./formula-session.js";
import type { ReferencePolicy } from "./structural.js";
import type { WorkbookEditor } from "./transactions.js";

/** Host interaction for an explicit, reversible data-loss warning. */
export type MergeOptions = Readonly<{
  /** A live feedback channel for the current view. Errors still reject the command. */
  feedback: Feedback<MergeSummary>;
  /** Enable the five-minute checkbox. Keep this store on the document,
   * dispose at permanent close and omit to require a decision every time. */
  deadlines?: Deadlines<symbol>;
  /** Authorize reads and writes across the affected rectangle, including undo and redo. */
  policy?: ReferencePolicy;
}>;

// Keep only the identity here. Decisions live in the host-owned store.
// Two editors sharing a menu configuration can never mute each other.
const keys = new WeakMap<WorkbookEditor, symbol>();
function key(editor: WorkbookEditor) {
  let id = keys.get(editor);
  if (!id) keys.set(editor, (id = Symbol("merge")));
  return id;
}
function count(n: number) {
  return n.toLocaleString("en-US") + (n === 1 ? " value" : " values");
}
function history(summary: MergeSummary) {
  return [
    summary.clearsRedo ? "This clears redo." : "",
    summary.mayExpireUndo ? "Older undo steps may expire." : "",
  ]
    .filter(Boolean)
    .join(" ");
}

function prompt(s: MergeSummary, allowMute: boolean) {
  const kept = s.ownerBlank
    ? s.owner + " is empty and will stay empty."
    : "Only the contents of " + s.owner + " will be kept.";
  return {
    title: "Merge " + s.range + "?",
    message:
      kept + " This removes " + count(s.removed) + " from " + s.sheetName + ".",
    action: "Merge",
    detail: s,
    muteLabel: allowMute
      ? "Don't show again for 5 minutes in this workbook"
      : undefined,
  };
}

// A committed transaction must report success even if a host callback
// loses its surface or the workbook closes while subscribers are running.
function afterCommit(effect: () => unknown) {
  try {
    void Promise.resolve(effect()).catch(() => undefined);
  } catch {
    // The edit is already visible. Retrying it could discard more data.
  }
}

/**
 * Create a merge command that can clear populated non-owner cells after
 * explicit confirmation. Empty interiors require no prompt. A five-minute
 * decision starts only after a successful change. Every use checks the
 * original selection, permissions and validators again, even while muted.
 *
 * @example
 * ```ts
 * const deadlines = createDeadlines<symbol>();
 * const tools = cellTools({merge: reviewedMerge({feedback, deadlines})});
 * // Keep deadlines when remounting. Dispose it when closing the workbook.
 * ```
 */
export function reviewedMerge({
  feedback,
  deadlines,
  policy,
}: MergeOptions): MenuCommand["run"] {
  return async ({ presenter, snapshot, closed }) => {
    const inactive = () => !!closed?.() || feedback.closed();
    if (inactive()) return;
    const { entry } = entrySession(presenter, snapshot);
    const id = key(entry.editor);
    const review = reviewSelection(presenter, policy, inactive);
    try {
      const { summary } = review;
      if (!summary.removed) {
        review.commit(true);
        return;
      }
      const muted = deadlines?.active(id) === true;
      if (inactive()) return;
      entrySession(presenter, snapshot);
      const choice = muted
        ? "accept"
        : await feedback.confirm(prompt(summary, !!deadlines));
      if (
        inactive() ||
        !(choice === "accept" || (choice === "mute" && deadlines))
      )
        return;
      const revision = review.commit(true);
      if (revision !== summary.revision + 1) return;
      if (choice === "mute")
        afterCommit(() => deadlines!.start(id, 5 * 60_000));
      afterCommit(() => {
        if (inactive()) return;
        return feedback.notify({
          severity: "info",
          summary:
            "Merged " +
            summary.range +
            " and removed " +
            count(summary.removed) +
            ".",
          detail: history(summary) || undefined,
          undoRevision: revision,
          undoLabel: "Undo merge",
        });
      });
    } finally {
      review.cancel();
    }
  };
}

import { checkVisibility, SheetVisibilityError } from "./visibility-policy.js";
import type {
  EntryActions,
  WorkbookEditor,
  workbookEditor,
} from "./transactions.js";

import { createWorkbook, type Worksheet, type Workbook } from "./workbook.js";
import type { SheetDelta } from "./changes.js";

// Keep roster observers private to the authored workbook. View state is
// reset before public subscribers, even when a nested change is queued.
type Reconcile = ((
  unavailable?: string,
  fallback?: string,
) => (() => void) | undefined) & {
  pending: () => boolean;
};
// Prefer stable editor handles. A wrapper may return its own cached
// snapshot and two independent editors may share that exact snapshot.
const sessions = new WeakMap<object, Set<Reconcile>>();
function handles(editor: WorkbookEditor) {
  return [
    editor,
    editor.getWorkbook,
    editor.getChangeRevision,
    editor.subscribeChanges,
    editor.subscribe,
    editor.registerValidator,
  ];
}

// Some hosts bind every method and wrap both subscriptions and cleanup.
// In that case identify the owner during a dedicated read, away from any
// auxiliary subscriptions. A nested presenter gets its own lookup scope.
let collecting: ((book: Workbook, views: Set<Reconcile>) => void) | undefined;
function session(editor: WorkbookEditor, book: Workbook) {
  for (const handle of handles(editor)) {
    const views = sessions.get(handle);
    if (views) return views;
  }
  let match: Set<Reconcile> | undefined;
  const previous = collecting;
  collecting = (current, observers) => {
    if (current === book) match = observers;
  };
  try {
    editor.getWorkbook();
  } finally {
    collecting = previous;
  }
  return match;
}

// Keep owner identity off the public presenter. Spreading a view or sharing
// its immutable snapshot must never associate a different view with a grant.
export const sheetViewOwners = new WeakMap<object, WorkbookEditor>();
function watch(
  presenter: object,
  editor: WorkbookEditor,
  book: Workbook,
  leave: (id: string, fallback?: string) => (() => void) | undefined,
  update: () => void,
  pending: () => boolean,
) {
  const views = session(editor, book);
  if (!views) return;
  function reconcile(lost?: string, fallback?: string) {
    const cleanup = lost ? leave(lost, fallback) : undefined;
    update();
    return cleanup;
  }
  reconcile.pending = pending;
  views.add(reconcile);
  sheetViewOwners.set(presenter, editor);
  return () => {
    sheetViewOwners.delete(presenter);
    views.delete(reconcile);
  };
}
// This hook only exists once a host opts into roster actions. A private
// registration never installs a grant on another editor or view.
export let watchSheets: typeof watch | undefined;
export function sheetObservers() {
  watchSheets = watch;
  const views = new Set<Reconcile>();
  // Choose the neighbor under the final guard. Keep that decision with this
  // delta even when publishing it leads to another edit or history reversal.
  const neighbors = new WeakMap<SheetDelta, string>();
  function pending() {
    for (const view of views) if (view.pending()) return true;
    return false;
  }
  function check(
    sheets: readonly Worksheet[],
    delta: Extract<SheetDelta, { action: "visibility" }>,
  ) {
    const fallback = checkVisibility(sheets, delta);
    if (pending()) throw new SheetVisibilityError("pending");
    return fallback;
  }
  return {
    bind(editor: WorkbookEditor) {
      for (const handle of handles(editor)) sessions.set(handle, views);
    },
    reading(book: Workbook) {
      collecting?.(book, views);
    },
    pending,
    check,
    // Only the private grant creates sheet deltas. Keep the roster writer
    // and its inverse out of editors which have a fixed roster.
    apply(sheets: Worksheet[], delta: SheetDelta) {
      switch (delta.action) {
        case "add":
          sheets.push(createWorkbook([delta]).sheets[0]);
          break;
        case "remove":
          // LIFO history rolls back every edit on this sheet before its creation.
          sheets.pop();
          break;
        case "visibility": {
          const target = check(sheets, delta);
          if (target) neighbors.set(delta, target);
          // A sheet's physical position, stored blocks and formula owners stay put.
          const next = { ...sheets[delta.index] };
          if (delta.value === "visible") delete next.visibility;
          else next.visibility = delta.value;
          sheets[delta.index] = Object.freeze(next);
          break;
        }
      }
    },
    invert(delta: SheetDelta): SheetDelta {
      if (delta.action === "visibility")
        return Object.freeze({
          ...delta,
          previous: delta.value,
          value: delta.previous,
        });
      return Object.freeze({
        ...delta,
        action: delta.action === "add" ? "remove" : "add",
      });
    },
    reconcile(delta: SheetDelta) {
      const fallback = neighbors.get(delta);
      const lost = delta.action === "remove" || fallback ? delta.id : undefined;
      const cleanup: (() => void)[] = [];
      for (const view of [...views]) {
        if (!views.has(view)) continue;
        try {
          const cancel = view(lost, fallback);
          if (cancel) cleanup.push(cancel);
        } catch {
          console.error("Sheet view refresh failed");
        }
      }
      // A host may implement paste cleanup by submitting another change.
      // Defer those callbacks until every view has reset the removed sheet.
      for (const cancel of cleanup) cancel();
    },
  };
}

type Attach = Parameters<NonNullable<Parameters<typeof workbookEditor>[1]>>;
// Carry a roster-only proposal through the same revision, validation and
// history path as other edits. Expose only the appropriate public actions.
export function sheetWriter(
  prepare: Attach[2],
  publish: Attach[3],
): EntryActions["changeSheet"] {
  return (base, sheet) =>
    publish(
      prepare(
        base,
        [],
        "history",
        undefined,
        undefined,
        undefined,
        undefined,
        sheet,
      ),
      "apply",
    );
}

/** Only hosts that explicitly request sheet creation on a new workbook
 * receive this capability. Keep it separate from cell and formula entry. */
export type SheetCreation = Readonly<{
  /** The only editor on which this capability can create a worksheet. */
  editor: WorkbookEditor;
  /** Append one blank sheet, without activating a view. Returns the added
   * sheet's stable ID and the revision at which the addition was published.
   * A synchronous subscriber might already have made a later change.
   * @throws Error on stale revision, failed validation or a 129th sheet.
   * @example const added = sheets.add(editor.getChangeRevision());
   */
  add: (
    baseRevision: number,
  ) => Readonly<{ sheetId: string; revision: number }>;
}>;

export const creationGrants = new WeakSet<SheetCreation>();
export function sheetCreation(
  editor: WorkbookEditor,
  append: EntryActions["changeSheet"],
  roster: ReturnType<typeof sheetObservers>,
): SheetCreation {
  roster.bind(editor);
  const grant = Object.freeze({
    editor,
    add(base: number) {
      const { revision, sheets } = editor.getWorkbook();
      if (base !== revision) throw Error("Stale workbook revision");
      if (sheets.length >= 128)
        throw Error("A workbook can contain up to 128 worksheets.");
      const names = new Set(sheets.map((s) => s.name.toUpperCase()));
      let n = 1;
      while (names.has("SHEET " + n)) n++;
      // A branch can reuse a display name. Its ID must stay distinct from
      // both a host-defined ID and every previous addition, even after undo.
      let id = "sheet-" + (revision + 1);
      while (sheets.some((s) => s.id === id)) id += "-";
      const delta = Object.freeze({
        action: "add" as const,
        id,
        name: "Sheet " + n,
        index: sheets.length,
      });
      return Object.freeze({ sheetId: id, revision: append(base, delta) });
    },
  });
  creationGrants.add(grant);
  return grant;
}

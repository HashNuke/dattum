import { checkVisibility, SheetVisibilityError } from "./visibility-policy.js";
import type { EntryActions, WorkbookEditor } from "./transactions.js";

import { createWorkbook, type Worksheet } from "./workbook.js";
import type { SheetDelta } from "./changes.js";

// Keep roster observers private to the authored workbook. View state is
// reset before public subscribers, even when a nested change is queued.
type Reconcile = ((delta: SheetDelta) => (() => void) | undefined) & {
  pending?: () => boolean;
};
export const sheetViews = new WeakMap<
  WorkbookEditor["getChangeRevision"] | WorkbookEditor["subscribeChanges"],
  Set<Reconcile>
>();

export function observeSheets(editor: WorkbookEditor, views: Set<Reconcile>) {
  sheetViews.set(editor.getChangeRevision, views);
  sheetViews.set(editor.subscribeChanges, views);
}

export function sheetObservers() {
  const views = new Set<Reconcile>();
  function pending() {
    for (const view of views) if (view.pending?.()) return true;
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
    views,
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
          check(sheets, delta);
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
      const cleanup: (() => void)[] = [];
      for (const view of [...views]) {
        if (!views.has(view)) continue;
        try {
          const cancel = view(delta);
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
  append: EntryActions["appendSheet"],
  views: Set<Reconcile>,
): SheetCreation {
  observeSheets(editor, views);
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

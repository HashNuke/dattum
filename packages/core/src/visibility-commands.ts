import type { MenuCommand } from "./menus.js";
import { sheetViewOwners } from "./sheet-creation.js";
import { normalizeSheetName } from "./sheet-labels.js";
import {
  visibilityGrants,
  type SheetVisibilityActions,
} from "./sheet-visibility.js";
import { SheetVisibilityError } from "./visibility-policy.js";
import type { WorkbookPresenter } from "./workbook-presenter.js";

/** Only active while the host is choosing an ordinarily hidden worksheet.
 * Returns at most 50 stable IDs and display labels in workbook order.
 * Pass the number of matches already displayed as the offset when more is
 * true. Reset it to zero for a new query. Returns no matches after the
 * decision, document, selection or view changes.
 * @throws RangeError for a negative or non-integer offset during a search.
 */
export type HiddenSheetSearch = (
  query?: string,
  offset?: number,
) => Readonly<{
  matches: ReturnType<SheetVisibilityActions["listHidden"]>;
  more: boolean;
}>;

// A host might retain the search function after closing a picker. Disconnect
// the list and the presenter at that boundary, even if the chooser rejects.
function whileChoosing(read: HiddenSheetSearch | undefined) {
  return {
    search: (query?: string, offset?: number) =>
      read?.(query, offset) ?? { matches: [], more: false },
    close() {
      read = undefined;
    },
  };
}

/** Commands for a View menu, sheet strip or other custom surface. */
export type SheetVisibilityCommands = Readonly<{
  /** Opens the chooser for an ordinarily hidden sheet. ID `hiddenSheets`. */
  show: MenuCommand;
  /** Hides this view's active sheet. ID `hideSheet`. Absent for imports. */
  hide?: MenuCommand;
}>;

/** Bind Hide and Show to one presenter on the editor that granted them.
 * Assign the returned commands to a custom menu or invoke them directly
 * with the same presenter and current snapshot. Return the selected ID
 * from choose, or undefined to cancel. A restored tab stays in file order.
 * No automatic switch occurs. Use blocked to check external work such as
 * a pending document replacement. It must synchronously read current state.
 *
 * @throws SheetVisibilityError on a mismatched owner or stale request.
 * A validator can also reject the edit. Dispose the menu with the presenter.
 * @example
 * ```ts
 * const commands = sheetVisibilityCommands(visibility, presenter, async search => {
 *   const [sheet] = search("Rates").matches;
 *   return sheet && await confirmShow(sheet.label) ? sheet.id : undefined;
 * });
 * ```
 */
export function sheetVisibilityCommands(
  actions: SheetVisibilityActions,
  owner: WorkbookPresenter,
  choose: (
    search: HiddenSheetSearch,
  ) => string | undefined | Promise<string | undefined>,
  blocked: () => boolean = () => false,
): SheetVisibilityCommands {
  function bound() {
    return (
      visibilityGrants.has(actions) &&
      sheetViewOwners.get(owner) === actions.editor
    );
  }
  if (!bound()) throw new SheetVisibilityError("unavailable");
  type Context = Parameters<MenuCommand["run"]>[0];
  function current(snapshot: Context["snapshot"]) {
    return (
      blocked() === false &&
      bound() &&
      snapshot.mode === "navigate" &&
      owner.getSnapshot() === snapshot &&
      actions.editor.getWorkbook() === snapshot.book
    );
  }
  function check({
    presenter,
    snapshot,
    closed,
  }: Pick<Context, "presenter" | "snapshot" | "closed">) {
    if (presenter !== owner || closed?.() || !current(snapshot))
      throw new SheetVisibilityError("stale");
    owner.assertSelection(snapshot);
  }
  // A host rule can synchronously close the menu or move the selection.
  // Validate again after those rules. Nested edits published by subscribers
  // have a new workbook and must not inherit the original command's guards.
  function commit(
    context: Pick<Context, "presenter" | "snapshot" | "closed">,
    write: () => void,
  ) {
    check(context);
    const stop = actions.editor.registerValidator((_, book) => {
      if (book === context.snapshot.book) check(context);
      return [];
    });
    try {
      write();
    } finally {
      stop();
    }
  }
  const show: MenuCommand = {
    id: "hiddenSheets",
    label: "Hidden sheets",
    enabled: ({ snapshot }) =>
      current(snapshot) && actions.getSnapshot().canShow,
    async run({ presenter, snapshot, closed }) {
      const context = { presenter, snapshot, closed };
      check(context);
      const state = actions.getSnapshot();
      if (!state.canShow)
        throw new SheetVisibilityError(
          state.pending ? "pending" : "unavailable",
        );
      const rows = actions.listHidden();
      const picker = whileChoosing((query = "", offset = 0) => {
        if (!Number.isSafeInteger(offset) || offset < 0)
          throw new RangeError("Invalid worksheet offset");
        const text = normalizeSheetName(query);
        if (closed?.() || !current(snapshot) || !actions.getSnapshot().canShow)
          return { matches: [], more: false };
        const matches = [];
        for (const row of rows) {
          if (!normalizeSheetName(row.label).includes(text)) continue;
          if (offset > 0) {
            offset--;
            continue;
          }
          if (matches.length === 50) return { matches, more: true };
          matches.push(row);
        }
        return { matches, more: false };
      });
      let id;
      try {
        id = await choose(picker.search);
      } finally {
        picker.close();
      }
      if (id === undefined || closed?.()) return;
      commit(context, () => actions.show(snapshot.revision, id));
    },
  };
  if (!actions.hide) return Object.freeze({ show: Object.freeze(show) });
  const hide: MenuCommand = {
    id: "hideSheet",
    label: "Hide sheet",
    enabled: ({ snapshot }) =>
      current(snapshot) && actions.getSnapshot().canHide,
    run({ presenter, snapshot, closed }) {
      commit({ presenter, snapshot, closed }, () =>
        actions.hide!(snapshot.revision, snapshot.sheetId),
      );
    },
  };
  return Object.freeze({
    show: Object.freeze(show),
    hide: Object.freeze(hide),
  });
}

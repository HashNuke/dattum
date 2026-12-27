import { freeze, empty } from "./immutable.js";
import { sheetLabels, normalizeSheetName } from "./sheet-labels.js";
import { observeSheets, type sheetObservers } from "./sheet-creation.js";
import type { EntryActions, WorkbookEditor } from "./transactions.js";
import { SheetVisibilityError } from "./visibility-policy.js";
import { isVisible } from "./workbook.js";

type Change = (
  baseRevision: number,
  sheetId: string,
) => Readonly<{ revision: number; sheetId: string }>;

/** An editor-bound capability. Keep it separate from document snapshots and
 * invoke methods on the original object. A local file may offer only Show.
 * No ordinary action reveals or modifies a veryHidden sheet.
 * @example
 * const state = actions.getSnapshot();
 * if (state.canHide) actions.hide?.(state.revision, activeSheetId);
 */
export type SheetVisibilityActions = Readonly<{
  /** The only editor on which this capability works. */
  editor: WorkbookEditor;
  /** Read current availability without disclosing any worksheet names.
   * Check again after navigation, editing, a change event or a pending dialog. */
  getSnapshot(): Readonly<{
    revision: number;
    hidden: number;
    canHide: boolean;
    canShow: boolean;
    pending: boolean;
  }>;
  /** Deliberately request only normally hidden worksheet labels. Use each
   * stable ID for Show. Search folds case and repeated whitespace. */
  listHidden(
    query?: string,
  ): readonly Readonly<{ id: string; label: string }>[];
  /** Restore a normally hidden sheet in place. Does not switch any views.
   * Returns the revision at publication, even if a subscriber edited again.
   * @throws SheetVisibilityError for stale requests, inaccessible targets or drafts.
   * Host validators may reject this edit as well. */
  show: Change;
  /** Hide a visible sheet. Omitted on file-backed actions. At least one sheet
   * must remain visible. Hidden sheets are still readable by workbook hosts.
   * @throws SheetVisibilityError for a stale request, a pending draft, the last
   * visible sheet or an inaccessible target. Validators can also reject it. */
  hide?: Change;
}>;

export const visibilityGrants = new WeakSet<SheetVisibilityActions>();

// Install before the editor reaches the host. A later validator can start a
// draft, so the roster checks the transition again just before publication.
export function visibilityActions(
  editor: WorkbookEditor,
  commit: EntryActions["appendSheet"],
  roster: ReturnType<typeof sheetObservers>,
  mode: "author" | "restore",
): SheetVisibilityActions {
  const { getWorkbook } = editor;
  observeSheets(editor, roster.views);
  editor.registerValidator(
    (_, book, _formats, _layout, _conditions, _tables, sheet) => {
      if (sheet?.action === "visibility") roster.check(book.sheets, sheet);
      return empty;
    },
  );
  function read(owner: SheetVisibilityActions) {
    if (owner !== grant) throw new SheetVisibilityError("unavailable");
    return getWorkbook();
  }
  function change(
    owner: SheetVisibilityActions,
    base: number,
    id: string,
    hide: boolean,
  ) {
    const { revision, sheets } = read(owner);
    if (base !== revision) throw new SheetVisibilityError("stale");
    const index = sheets.findIndex((s) => s.id === id);
    const target = sheets[index];
    // Resolve inaccessible targets before entering validation. Even a nested
    // request or exhausted revision must treat these IDs like missing IDs.
    const previous = hide ? "visible" : "hidden";
    if (!target || (target.visibility ?? "visible") !== previous)
      throw new SheetVisibilityError("unavailable");
    const delta = freeze({
      action: "visibility" as const,
      id,
      index,
      name: target.name,
      previous,
      value: hide ? ("hidden" as const) : ("visible" as const),
    } as const);
    return freeze({ revision: commit(base, delta), sheetId: id });
  }
  const author = mode === "author";
  const grant: SheetVisibilityActions = freeze({
    editor,
    getSnapshot() {
      const { revision, sheets } = read(this);
      const pending = roster.pending();
      const available = !pending && revision < Number.MAX_SAFE_INTEGER;
      const hidden = sheets.filter((s) => s.visibility === "hidden").length;
      return freeze({
        revision,
        hidden,
        canHide: author && available && sheets.filter(isVisible).length > 1,
        canShow: available && hidden > 0,
        pending,
      });
    },
    listHidden(query = "") {
      const hidden = read(this).sheets.filter((s) => s.visibility === "hidden");
      const label = sheetLabels(hidden),
        search = normalizeSheetName(query);
      return freeze(
        hidden
          .filter((s) => normalizeSheetName(s.name).includes(search))
          .map((s) => freeze({ id: s.id, label: label(s) })),
      );
    },
    show(base: number, id: string) {
      return change(this, base, id, false);
    },
    ...(author && {
      hide(this: SheetVisibilityActions, base: number, id: string) {
        return change(this, base, id, true);
      },
    }),
  });
  visibilityGrants.add(grant);
  return grant;
}

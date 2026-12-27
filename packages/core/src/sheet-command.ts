import { entrySession, commitWorksheet } from "./formula-session.js";
import type { MenuCommand } from "./menus.js";
import type { WorkbookPresenter } from "./workbook-presenter.js";
import { creationGrants, type SheetCreation } from "./sheet-creation.js";

/** Append and activate a blank worksheet from a menu or custom button.
 * The current presenter must have authored entry on the same editor.
 * Supply a synchronous blocked callback for pending host decisions or tools.
 * The callback should only read state. A later selection or draft takes
 * precedence over automatic navigation.
 *
 * @throws Error if the view is stale, blocked or lacks authority, or if a
 * validator rejects the edit. Dispose any menus before releasing the view.
 * @example
 * ```ts
 * const add = sheetCommand(sheets,presenter);
 * const menus = { bar: [{ label: "Insert", items: [add.id] }], commands: [add] };
 * ```
 */
export function sheetCommand(
  creation: SheetCreation,
  owner: WorkbookPresenter,
  blocked: () => boolean = () => false,
): MenuCommand {
  if (!creationGrants.has(creation))
    throw Error("Invalid sheet creation grant.");
  const { editor } = creation;
  return {
    id: "addSheet",
    label: "Sheet",
    enabled({ snapshot }) {
      if (
        snapshot.mode !== "navigate" ||
        !snapshot.canEditCells ||
        snapshot.book.sheets.length >= 128
      )
        return false;
      try {
        return (
          blocked() === false &&
          entrySession(owner, snapshot).entry.editor === editor
        );
      } catch {
        return false;
      }
    },
    run({ presenter, snapshot, closed }) {
      const session = entrySession(presenter, snapshot);
      if (presenter !== owner || session.entry.editor !== editor)
        throw Error("Sheet creation belongs to a different workbook.");
      const inactive = () => !!closed?.() || blocked() !== false;
      if (inactive()) throw Error("Sheet creation unavailable.");
      const intent = session.intent();
      let sheetId: string | undefined;
      const revision = commitWorksheet(
        presenter,
        session,
        snapshot,
        () => {
          const result = creation.add(snapshot.revision);
          sheetId = result.sheetId;
          return result.revision;
        },
        inactive,
      );
      // The command is committed. A subscriber can have closed a menu,
      // activated another tab, or already undone the insertion.
      try {
        if (
          sheetId &&
          !inactive() &&
          !session.closed() &&
          intent === session.intent() &&
          revision === editor.getChangeRevision()
        )
          presenter.activate(sheetId);
      } catch {
        // A host can detach while the write is being delivered. The
        // new sheet is already committed and must never be retried.
      }
    },
  };
}

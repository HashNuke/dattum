import { sheetObservers, sheetWriter } from "./sheet-creation.js";
import {
  visibilityActions,
  type SheetVisibilityActions,
} from "./sheet-visibility.js";
import {
  workbookEditor,
  type WorkbookEditor,
  type EntryActions,
} from "./transactions.js";
import type { Workbook } from "./workbook.js";

/** Create an independent Show-only session for a verified unprotected import.
 * Implementing a file codec is an explicit trust boundary. Call this only after
 * checking the file permits changes to its worksheet roster. This assertion is
 * the host's responsibility. For `@dattum/xlsx` use the file-session factory supplied by that package.
 *
 * The new editor has scalar editing and history, including undo of Show. No
 * sheet creation, Hide, automatic calculation or `FormulaEntry` is installed.
 * Hosts still have the ordinary `WorkbookEditor` API, including `applyFormulas`.
 * Never serialize the returned actions. Keep original file warnings and
 * download restrictions even after showing the last hidden worksheet.
 *
 * @throws Error on an invalid workbook, missing import assertion or no
 * normally hidden worksheet.
 * @example
 * ```ts
 * const session = createRestorableWorkbook({source:"unprotected-import",workbook});
 * const {revision} = session.visibility.getSnapshot();
 * const [choice] = session.visibility.listHidden();
 * if (choice && await confirmShow(choice.label)) {
 *   // The original revision protects against an intervening edit.
 *   session.visibility.show(revision, choice.id);
 * }
 * ```
 */
export function createRestorableWorkbook({
  source,
  workbook,
}: {
  source: "unprotected-import";
  workbook: Workbook;
}): Readonly<{
  editor: WorkbookEditor;
  visibility: Omit<SheetVisibilityActions, "hide">;
}> {
  if (source !== "unprotected-import")
    throw Error("Verify an unprotected import before restoring worksheets.");
  const roster = sheetObservers();
  let write!: EntryActions["changeSheet"];
  const editor = workbookEditor(
    workbook,
    (_references, _proposals, prepare, publish) => {
      write = sheetWriter(prepare, publish);
    },
    roster,
  );
  if (!editor.getWorkbook().sheets.some((s) => s.visibility === "hidden"))
    throw Error("No hidden worksheet can be restored.");
  return Object.freeze({
    editor,
    visibility: visibilityActions(editor, write, roster, "restore"),
  });
}

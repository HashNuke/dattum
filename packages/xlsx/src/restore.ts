import { createRestorableWorkbook } from "@dattum/core";
import { XlsxError } from "./job.js";
import type { XlsxImport } from "./index.js";

// Worker transfer strips object identity. Register only the immutable result
// reconstructed by this library instance, never the source counts or worker data.
export const restorable = new WeakSet<XlsxImport>();

/** Start one editor with Show for the original result of an opt-in import.
 * Use this only when the file contains at least one ordinarily hidden sheet.
 * Keep the original result, warnings and bytes. Reopen the file to start an
 * independent session. Hidden worksheets can contain sensitive data. Ask for
 * confirmation before showing the selected sheet. The original file and
 * its download restrictions are unchanged by Show or Undo.
 *
 * @throws XlsxError for a copied, ineligible or already used result. The
 * editor cannot create sheets, hide tabs or reveal veryHidden worksheets
 * through these actions. Host code can read all the data.
 * @example
 * ```ts
 * const result = await importXlsx(bytes, { includeHiddenSheets: true });
 * if (result.workbook.sourceHiddenSheets?.hidden) {
 *   const { visibility } = createRestorableXlsx(result);
 *   const { revision } = visibility.getSnapshot();
 *   const [sheet] = visibility.listHidden();
 *   if (sheet && await confirmShow(sheet.label))
 *     visibility.show(revision, sheet.id);
 * }
 * ```
 */
export function createRestorableXlsx(
  result: XlsxImport,
): ReturnType<typeof createRestorableWorkbook> {
  if (restorable.delete(result)) {
    const { workbook } = result;
    const counts = workbook.sourceHiddenSheets;
    if (
      counts?.hidden &&
      workbook.sheets.filter((s) => s.visibility === "hidden").length ===
        counts.hidden &&
      workbook.sheets.filter((s) => s.visibility === "veryHidden").length ===
        counts.veryHidden
    )
      return createRestorableWorkbook({
        source: "unprotected-import",
        workbook,
      });
  }
  throw new XlsxError(
    "invalid",
    "Open the original import again with hidden worksheets enabled.",
  );
}

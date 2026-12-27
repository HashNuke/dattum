import {
  visibleSheets,
  type DeletionSummary,
  type Feedback,
  type MenuCommand,
  type MergeSummary,
} from "@dattum/core";
import type { XlsxDialect, XlsxExportReview } from "@dattum/xlsx";
import type { AuthoredDocument, Workspace } from "./workspace";
import { save } from "./save";

export type SheetDecision = DeletionSummary | MergeSummary | XlsxExportReview;
type DownloadCodec = Pick<
  typeof import("./workbook-codec"),
  "reviewXlsxExport" | "exportXlsx"
>;

/** Keep consent and the eventual bytes tied to the same workbook and
 * revision. A transition into an edit or paste is significant even if it
 * ends before the next await completes. */
export function sheetDownload(
  store: Workspace,
  doc: AuthoredDocument,
  feedback: Feedback<SheetDecision>,
  owner: AbortSignal,
  dialect: XlsxDialect,
  load: () => Promise<DownloadCodec> = () => import("./workbook-codec.js"),
): MenuCommand {
  const strict = dialect === "strict";
  return {
    id: strict ? "sheet:downloadStrict" : "sheet:download",
    label: strict ? "Download Strict XLSX" : "Download XLSX",
    async run({ snapshot, presenter, closed }) {
      const { book, sheetId, revision } = snapshot;
      const { tabVersion, inputVersion } = doc;
      const { activation } = store;
      const hidden = visibleSheets(book).length !== book.sheets.length;
      // For an ordinary file clicking Download already fixes its opening tab.
      // Hidden files need an additional answer before navigation is harmless.
      let approved = !hidden;
      const job = new AbortController();
      const cancel = () => job.abort();
      function current() {
        if (job.signal.aborted) return false;
        if (
          owner.aborted ||
          closed?.() ||
          feedback.closed() ||
          presenter !== doc.presenter ||
          presenter.isDisposed() ||
          store.activation !== activation ||
          store.getSnapshot().active !== doc
        ) {
          cancel();
          return false;
        }
        const now = presenter.getSnapshot();
        if (
          doc.editor.getChangeRevision() === revision &&
          doc.editor.getWorkbook() === book &&
          now.mode === "navigate" &&
          doc.inputVersion === inputVersion &&
          (approved ||
            (doc.tabVersion === tabVersion && now.sheetId === sheetId))
        )
          return true;
        cancel();
        feedback.notify({
          severity: "warning",
          summary:
            "Workbook changed. Check the active sheet and download again.",
        });
        return false;
      }
      if (!current()) return;
      const stop = presenter.subscribe(current);
      const unwatch = store.subscribe(current);
      owner.addEventListener("abort", cancel, { once: true });
      const options = {
        mode: "formatted",
        source: "new",
        activeSheetId: sheetId,
        blocked: [],
        dialect,
        ...(hidden ? { includeHiddenSheets: true } : {}),
        signal: job.signal,
      } as const;
      try {
        const codec = await load();
        if (!current()) return;
        if (hidden) {
          const detail = await codec.reviewXlsxExport(book, options);
          if (!current()) return;
          const answer = await feedback.confirm(
            {
              title: "Download hidden sheets?",
              message: "Anyone with this file can read its hidden sheets.",
              action: "Download",
              detail,
            },
            job.signal,
          );
          if (answer !== "accept" || !current()) return;
          approved = true;
        }
        const bytes = await codec.exportXlsx(book, options);
        if (current())
          save(bytes, strict ? "Spreadsheet-strict.xlsx" : "Spreadsheet.xlsx");
      } catch (error) {
        // A withdrawn job may still deliver a late worker rejection.
        if (current()) throw error;
      } finally {
        owner.removeEventListener("abort", cancel);
        unwatch();
        stop();
      }
    },
  };
}

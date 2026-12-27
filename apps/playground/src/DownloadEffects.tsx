import type { XlsxExportReview } from "@dattum/xlsx";

/** Describe only the approved visible tab and the two counts. Hidden
 * worksheet names and cells never enter the dialog or its accessible text. */
export function DownloadEffects({
  summary,
  message,
}: {
  summary: XlsxExportReview;
  message: string;
}) {
  const { mode, hidden, veryHidden, dialect, openingSheet } = summary;
  const format = mode === "formatted" ? "Formatted XLSX" : "Data-only XLSX";
  return (
    <>
      <p>{message}</p>
      <dl className="download-summary">
        <dt>Includes</dt>
        <dd className="download-counts">
          <span>
            {hidden} hidden {hidden === 1 ? "sheet" : "sheets"}
          </span>
          <span>
            {veryHidden} very hidden {veryHidden === 1 ? "sheet" : "sheets"}
          </span>
        </dd>
        <dt>Opens on</dt>
        <dd>
          <bdi>{openingSheet}</bdi>
        </dd>
        <dt>File</dt>
        <dd>
          {format} · {dialect === "strict" ? "Strict" : "Transitional"}
        </dd>
      </dl>
      <p>
        Formulas are stored without saved results. The file requests calculation
        on open.
      </p>
      {mode === "data-only" && (
        <p>This copy omits formatting, merges and column widths.</p>
      )}
      <p>
        After you reopen this copy in Dattum, you can’t save further edits to
        it. Keep your original workbook.
      </p>
    </>
  );
}

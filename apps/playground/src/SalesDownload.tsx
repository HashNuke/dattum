import type { XlsxDialect } from "@dattam/xlsx";
import { useLayoutEffect, useState, useId } from "react";
import {
  createSpreadsheet,
  createTableSource,
  type Workbook,
  type PivotReport,
} from "@dattam/core";
import { save } from "./save";
import { money } from "./sales-table";
/** Reopen the exact bytes in a fresh worker and check the table, layout
 * and total before offering the requested local download. */
export function SalesDownload({
  dialect,
  setDialect,
  book,
  pivot,
}: {
  dialect: XlsxDialect;
  setDialect: (dialect: XlsxDialect) => void;
  book: Workbook;
  pivot: PivotReport;
}) {
  const group = useId();
  const [job, start] = useState<{
      controller: AbortController;
      withReport: boolean;
    }>(),
    [status, report] = useState("");
  useLayoutEffect(() => () => job?.controller.abort(), [job]);
  const d = pivot.definition;
  const supported =
    !d.filter &&
    d.aggregate === "sum" &&
    d.value === "Amount" &&
    [d.column, d.row].every((f) => ["Region", "Product"].includes(f));
  async function download(withReport = false) {
    if (job) {
      job.controller.abort();
      report("Cancelled");
      return;
    }
    const task = new AbortController(),
      signal = task.signal;
    start({ controller: task, withReport });
    report(withReport ? "Writing PivotTable…" : "Writing table…");
    try {
      const { exportXlsx, importXlsx } = await import("@dattam/xlsx");
      // Extend the sample’s currency range to cover every appended row.
      const formats = book.formats?.map((range) => ({
        ...range,
        rows: book.tables![0].rows - 1,
      }));
      const bytes = await exportXlsx(
        { ...book, formats },
        {
          dialect,
          mode: "formatted",
          source: "new",
          blocked: [],
          pivot: withReport
            ? {
                source: pivot.source,
                revision: pivot.revision,
                definition: d,
                sheetId: "summary",
              }
            : undefined,
          signal,
        },
      );
      const {
        workbook,
        pivot: reopened,
        dialect: observed,
      } = await importXlsx(bytes, { signal });
      if (signal.aborted) return;
      if (
        observed !== dialect ||
        !!reopened !== withReport ||
        workbook.tables?.[0]?.product?.field !== "Amount"
      )
        throw Error("Could not verify the downloaded workbook");
      const suffix = dialect === "strict" ? "-strict.xlsx" : ".xlsx";
      const source = createTableSource(
        createSpreadsheet({ workbook }),
        "SalesData",
      );
      try {
        const rows = source.binding().rows,
          total = source.sum("SalesData[Amount]");
        if (withReport) {
          if (
            !reopened ||
            reopened.definition.row !== d.row ||
            reopened.definition.column !== d.column ||
            reopened.definition.value !== d.value ||
            reopened.definition.aggregate !== d.aggregate ||
            reopened.sourceSheetId !== workbook.sheets[0].id ||
            reopened.sheetId !== workbook.sheets[1].id ||
            total !== pivot.total.value
          )
            throw Error("Could not verify PivotTable");
          save(bytes, "sales-pivot" + suffix);
          report("Reopened PivotTable · " + money(total));
          return;
        }
        save(bytes, "sales-table" + suffix);
        report("Reopened SalesData · " + rows + " records · " + money(total));
      } finally {
        source.dispose();
      }
    } catch (e) {
      if (!signal.aborted)
        report(e instanceof Error ? e.message : "Download failed");
    } finally {
      start(undefined);
    }
  }
  return (
    <>
      <fieldset className="file-choice" disabled={!!job}>
        <legend>Download format</legend>
        {(["transitional", "strict"] as const).map((target) => (
          <label key={target}>
            <input
              type="radio"
              name={group}
              checked={dialect === target}
              onChange={() => {
                setDialect(target);
                report("");
              }}
            />
            {target === "strict" ? "Strict" : "Transitional"}
          </label>
        ))}
      </fieldset>
      <button disabled={job?.withReport === true} onClick={() => download()}>
        {job?.withReport === false ? "Cancel download" : "Download Sales table"}
      </button>
      <button
        disabled={
          job?.withReport === false ||
          !supported ||
          pivot.revision !== book.revision
        }
        onClick={() => download(true)}
      >
        {job?.withReport ? "Cancel download" : "Download PivotTable"}
      </button>
      {!supported && (
        <span>
          Choose Sum of Amount by Region and Product with no report filter.
        </span>
      )}
      <span role="status">{status}</span>
    </>
  );
}

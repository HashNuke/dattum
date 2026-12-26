import { useLayoutEffect, useState } from "react";
import {
  createSpreadsheet,
  createTableSource,
  type Workbook,
  type PivotReport,
} from "@dattam/core";
import { save } from "./save";
import { money } from "./sales-table";
export function SalesDownload({
  book,
  pivot,
}: {
  book: Workbook;
  pivot: PivotReport;
}) {
  const [job, start] = useState<AbortController>(),
    [status, report] = useState("");
  useLayoutEffect(() => () => job?.abort(), [job]);
  const d = pivot.definition;
  const supported =
    !d.filter &&
    d.aggregate === "sum" &&
    d.value === "Amount" &&
    [d.column, d.row].every((f) => ["Region", "Product"].includes(f));
  async function download(withReport = false) {
    const task = new AbortController(),
      signal = task.signal;
    start(task);
    report("Writing table…");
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
      const { workbook, pivot: reopened } = await importXlsx(bytes, { signal });
      if (signal.aborted) return;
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
            total !== pivot.total.value
          )
            throw Error("Could not verify PivotTable");
          save(bytes, "sales-pivot.xlsx");
          report("Reopened PivotTable · " + money(total));
          return;
        }
        save(bytes, "sales-table.xlsx");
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
      <button disabled={!!job} onClick={() => download()}>
        Download Sales table
      </button>
      <button
        disabled={!!job || !supported || pivot.revision !== book.revision}
        onClick={() => download(true)}
      >
        Download PivotTable
      </button>
      {!supported && (
        <span>
          Choose Sum of Amount by Region and Product with no report filter.
        </span>
      )}
      {job && (
        <button
          onClick={() => {
            job.abort();
            report("Cancelled");
          }}
        >
          Cancel download
        </button>
      )}
      <span role="status">{status}</span>
    </>
  );
}

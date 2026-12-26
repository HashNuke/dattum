import { useLayoutEffect, useState } from "react";
import {
  createSpreadsheet,
  createTableSource,
  type Workbook,
} from "@dattam/core";
import { save } from "./save";
import { money } from "./sales-table";
export function SalesDownload({ book }: { book: Workbook }) {
  const [job, start] = useState<AbortController>(),
    [status, report] = useState("");
  useLayoutEffect(() => () => job?.abort(), [job]);
  async function download() {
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
          signal,
        },
      );
      const { workbook } = await importXlsx(bytes, { signal });
      if (signal.aborted) return;
      const source = createTableSource(
        createSpreadsheet({ workbook }),
        "SalesData",
      );
      try {
        const rows = source.binding().rows,
          total = source.sum("SalesData[Amount]");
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
      <button disabled={!!job} onClick={download}>
        Download Sales table
      </button>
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

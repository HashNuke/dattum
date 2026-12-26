import { useLayoutEffect, useRef, useState } from "react";
import { browserEnvironment, downloadJson } from "./bench/browser";
import type { listWorkload } from "./bench/lists";

import type { tableWorkload } from "./bench/named-tables";
type Report = ReturnType<typeof listWorkload | typeof tableWorkload> & {
  environment: ReturnType<typeof browserEnvironment>;
};

/** Run the authored-sheet path separately from the array-only filter demo. */
export function DataMeasurements({ kind }: { kind: "list" | "table" }) {
  const worker = useRef<Worker | null>(null);
  const [report, setReport] = useState<Report>();
  const [status, setStatus] = useState("");
  function stop() {
    worker.current?.terminate();
    worker.current = null;
  }
  useLayoutEffect(() => stop, []);
  function run(rows: number) {
    stop();
    setReport(undefined);
    setStatus("Measuring…");
    try {
      const current = new Worker(new URL("./data-worker.ts", import.meta.url), {
        type: "module",
      });
      worker.current = current;
      const environment = browserEnvironment();
      current.onmessage = ({ data }) => {
        if (current !== worker.current) return;
        stop();
        setReport({ ...data, environment });
        setStatus("");
      };
      current.onerror = () => {
        if (current !== worker.current) return;
        stop();
        setStatus("Measurement failed.");
      };
      current.postMessage({ kind, rows });
    } catch {
      stop();
      setStatus("Worker unavailable.");
    }
  }
  return (
    <div aria-label={"Worksheet " + kind + " measurements"} role="region">
      <h2>Measure a worksheet {kind}</h2>
      {kind === "list" ? (
        <p>
          Run a three-column workbook in a worker. Sort by rank, combine two
          filters, copy 75 visible cells and edit one row. Each run checks the
          physical cell, undo and a change outside the list. Times exclude
          rendering.
        </p>
      ) : (
        <p>
          Build a named table with a calculated Amount column. Verify every row,
          undo and redo creation, edit a unit count and check append. At 100,000
          records the table must refuse another row. Times exclude rendering.
        </p>
      )}
      <div className="agent-actions">
        {[50000, 100000].map((rows) => (
          <button key={rows} onClick={() => run(rows)}>
            Measure {kind} with {rows} rows
          </button>
        ))}
        {status === "Measuring…" && (
          <button
            onClick={() => {
              stop();
              setStatus("Canceled");
            }}
          >
            Cancel measurement
          </button>
        )}
      </div>
      <p role="status">
        {status ||
          (report &&
            (report.scenario === "worksheet.table"
              ? report.formulas +
                " formulas · " +
                report.createdSteps +
                " undo step · " +
                report.total +
                " total · " +
                (report.appended === "limit"
                  ? "Append limit confirmed"
                  : "Appended amount " + report.appended)
              : report.matches +
                " matching rows · " +
                report.afterEdit +
                " after editing · " +
                report.restored +
                " after undo"))}
      </p>
      {report && (
        <>
          <p>
            {(report.scenario === "worksheet.table"
              ? [
                  ["Setup", report.setupMs],
                  ["Review", report.reviewMs],
                  ["Create and calculate", report.createMs],
                  ["Check", report.checkMs],
                  ["Undo", report.undoMs],
                  ["Redo", report.redoMs],
                  ["Edit", report.editMs],
                  ["Inspect", report.inspectMs],
                  [
                    report.appended === "limit" ? "Reject append" : "Append",
                    report.appendMs,
                  ],
                  ["Dispose", report.disposeMs],
                ]
              : [
                  ["Setup", report.setupMs],
                  ["Open", report.openMs],
                  ["Sort", report.sortMs],
                  ["Two filters", report.filterMs],
                  ["Copy", report.copyMs],
                  ["Edit", report.editMs],
                  ["Undo", report.undoMs],
                  ["Unrelated edit", report.unrelatedMs],
                  ["Dispose", report.disposeMs],
                ]
            )
              .map(([label, ms]) => label + " " + Number(ms).toFixed(1) + " ms")
              .join(" · ")}
          </p>
          <button onClick={() => downloadJson(report, report.scenario)}>
            Download {kind} report
          </button>
        </>
      )}
    </div>
  );
}

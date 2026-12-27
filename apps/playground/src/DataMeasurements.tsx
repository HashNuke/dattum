import type { addressWorkload } from "./bench/worksheet-addresses";
import type { sheetWorkload } from "./bench/worksheet-sheets";
import type { mergeWorkload } from "./bench/worksheet-merge";
import type { pivotFileWorkload } from "./bench/pivot-files";
import type { XlsxDialect } from "@dattam/xlsx";
import type { tableFileWorkload } from "./bench/table-files";
import type { reviewWorkload } from "./bench/change-review";
import type { clearWorkload } from "./bench/worksheet-clear";
import { useId, useLayoutEffect, useRef, useState } from "react";
import { browserEnvironment, downloadJson } from "./bench/browser";
import type { listWorkload } from "./bench/lists";

import type { worksheetPivotWorkload } from "./bench/worksheet-pivots";
import type { tableWorkload } from "./bench/named-tables";
type Report = Awaited<
  ReturnType<
    | typeof reviewWorkload
    | typeof addressWorkload
    | typeof sheetWorkload
    | typeof mergeWorkload
    | typeof clearWorkload
    | typeof listWorkload
    | typeof tableWorkload
    | typeof pivotFileWorkload
    | typeof tableFileWorkload
    | typeof worksheetPivotWorkload
  >
> & {
  environment: ReturnType<typeof browserEnvironment>;
};

/** Run the authored-sheet path separately from the array-only filter demo. */
export function DataMeasurements({
  kind,
}: {
  kind:
    | "list"
    | "table"
    | "pivot"
    | "clear"
    | "sheets"
    | "addresses"
    | "merge"
    | "changes";
}) {
  const worker = useRef<Worker | null>(null);
  const [report, setReport] = useState<Report>();
  const [status, setStatus] = useState("");
  const [target, setTarget] = useState<XlsxDialect | "memory">("memory");
  const group = useId();
  const fileChoice = kind === "table" || kind === "pivot";
  const nativePivot = kind === "pivot" && target !== "memory";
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
      const current =
        fileChoice && target !== "memory"
          ? new Worker(new URL("./table-file-worker.ts", import.meta.url), {
              type: "module",
            })
          : new Worker(new URL("./data-worker.ts", import.meta.url), {
              type: "module",
            });
      worker.current = current;
      const environment = browserEnvironment();
      current.onmessage = ({ data }) => {
        if (current !== worker.current) return;
        stop();
        if (data === null) {
          setStatus("Measurement failed.");
          return;
        }
        setReport({ ...data, environment });
        setStatus("");
      };
      current.onerror = () => {
        if (current !== worker.current) return;
        stop();
        setStatus("Measurement failed.");
      };
      current.postMessage({ kind, rows, dialect: target });
    } catch {
      stop();
      setStatus("Worker unavailable.");
    }
  }
  return (
    <div aria-label={"Worksheet " + kind + " measurements"} role="region">
      <h2>
        {kind === "addresses"
          ? "Measure name box navigation"
          : kind === "changes"
            ? "Measure change tracking"
            : kind === "sheets"
              ? "Measure sheet creation and navigation"
              : "Measure a worksheet " + kind}
      </h2>
      {kind === "addresses" ? (
        <p>
          Compare 200 jumps through the name box with the same destinations
          already resolved. Each run includes 100 sheet switches, 50 reversed
          ranges and visits to XFD1048576. Six paired runs alternate order in a
          worker. The medians exclude setup, warmup, result checks and
          rendering.
        </p>
      ) : kind === "changes" ? (
        <p>
          Change every row and apply 20 formats with and without tracking in a
          worker. Read 100 changes at a time, jump to a second sheet, then check
          undo and redo across a new baseline. Times exclude rendering.
        </p>
      ) : kind === "sheets" ? (
        <p>
          Switch between Sales and Summary 100 times before and after adding a
          sheet. Check a formula that refers to the new sheet through undo and
          redo. Times include calculation and change tracking in a worker and
          exclude rendering.
        </p>
      ) : kind === "merge" ? (
        <p>
          Review and merge the last 256 rows across 256 populated columns.
          Verify every value after undo and redo. Worker times exclude rendering
          and the wait for confirmation.
        </p>
      ) : kind === "clear" ? (
        <p>
          Clear the last row, undo, then clear the whole column with 256 merged
          cells nearby. Check every restored value and the single undo step in a
          worker. Times exclude rendering.
        </p>
      ) : nativePivot ? (
        <p>
          Write and reopen a PivotTable with 10,000 rows and five columns.
          Larger samples check that export stops at the 50,000 source cell
          limit. Use In memory to measure analysis at those sizes.
        </p>
      ) : kind === "pivot" ? (
        <p>
          Group every calculated amount in a five-column range. Filter to Tea,
          edit its last order and refresh. Check the first and last pages of
          records and reject stale links. Times exclude rendering.
        </p>
      ) : kind === "list" ? (
        <p>
          Run a three-column workbook in a worker. Sort by rank, combine two
          filters, copy 75 visible cells and edit one row. Each run checks the
          physical cell, undo and a change outside the list. Times exclude
          rendering.
        </p>
      ) : target !== "memory" ? (
        <p>
          Write a table, check its package links and reopen it in a worker.
          Verify every Amount formula after editing the last order. Timings
          exclude rendering.
        </p>
      ) : (
        <p>
          Build a named table with a calculated Amount column. Check the total,
          undo and redo creation, edit a unit count and check append. At 100,000
          records the table must refuse another row. Times exclude rendering.
        </p>
      )}
      {fileChoice && (
        <fieldset className="file-choice">
          <legend>{kind === "table" ? "Table" : "Pivot"} workload</legend>
          {(
            [
              ["memory", "In memory"],
              ["transitional", "Transitional XLSX"],
              ["strict", "Strict XLSX"],
            ] as const
          ).map(([key, title]) => (
            <label key={key}>
              <input
                type="radio"
                name={group}
                value={key}
                checked={target === key}
                onChange={() => {
                  stop();
                  setReport(undefined);
                  setStatus("");
                  setTarget(key);
                }}
              />
              {title}
            </label>
          ))}
        </fieldset>
      )}
      <div className="agent-actions">
        {(nativePivot ? [10000, 50000, 100000] : [50000, 100000]).map(
          (rows) => (
            <button key={rows} onClick={() => run(rows)}>
              Measure {kind} with {rows} rows
            </button>
          ),
        )}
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
      <p role="status">{status || (report && summary(report))}</p>
      {report && (
        <>
          <p>
            {timings(report)
              .map(([label, ms]) => label + " " + ms.toFixed(1) + " ms")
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

function summary(report: Report) {
  switch (report.scenario) {
    case "worksheet.changes":
      return (
        report.changed +
        " changed cells · " +
        report.details +
        " read per call · jumped to " +
        report.found +
        " · undo and redo verified"
      );
    case "worksheet.addresses":
      return (
        report.jumps +
        " jumps per run · " +
        report.rounds +
        " pairs · " +
        report.last +
        " reached · " +
        report.selected +
        " selected · " +
        report.changes +
        " edits"
      );
    case "worksheet.sheets":
      return (
        report.switches +
        " switches per run · " +
        report.added +
        " · " +
        report.steps +
        " undo step · " +
        report.selected +
        " restored · " +
        report.formulaResults.join(" → ")
      );
    case "worksheet.merge":
      return (
        report.range +
        " · " +
        report.removed +
        " values removed · " +
        report.steps +
        " undo step · " +
        report.restored +
        " restored"
      );
    case "worksheet.clear":
      return (
        report.cleared +
        " cells cleared · " +
        report.steps +
        " undo step · " +
        report.restored +
        " restored"
      );
    case "xlsx.pivot-limit":
      return (
        (report.dialect === "strict" ? "Strict" : "Transitional") +
        " XLSX · export refused · " +
        report.cells.toLocaleString() +
        " source cells exceed the " +
        report.limit.toLocaleString() +
        " limit"
      );
    case "xlsx.pivot":
      return (
        (report.dialect === "strict" ? "Strict" : "Transitional") +
        " XLSX · " +
        report.groups +
        " groups · " +
        report.total +
        " total · " +
        report.parts +
        " parts · " +
        report.fileBytes.toLocaleString() +
        " bytes"
      );
    case "xlsx.table":
      return (
        (report.dialect === "strict" ? "Strict" : "Transitional") +
        " XLSX · " +
        report.formulas +
        " formulas · " +
        report.total +
        " total · " +
        report.parts +
        " parts · " +
        report.fileBytes.toLocaleString() +
        " bytes"
      );
    case "worksheet.table":
      return (
        report.formulas +
        " formulas · " +
        report.createdSteps +
        " undo step · " +
        report.total +
        " total · " +
        (report.appended === "limit"
          ? "Append limit confirmed"
          : "Appended amount " + report.appended)
      );
    case "worksheet.pivot":
      return (
        report.rows +
        " source records · " +
        report.total +
        " total · " +
        report.filtered +
        " Tea · " +
        report.refreshed +
        " after refresh · " +
        report.references +
        " ID references · stale links refused"
      );
    default:
      return (
        report.matches +
        " matching rows · " +
        report.afterEdit +
        " after editing · " +
        report.restored +
        " after undo"
      );
  }
}
function timings(report: Report): [string, number][] {
  switch (report.scenario) {
    case "worksheet.changes":
      return [
        ["Setup", report.setupMs],
        ["Bulk edit", report.plainMs],
        ["Tracked edit", report.trackedMs],
        ["20 formats", report.plainStyleMs],
        ["20 tracked formats", report.trackedStyleMs],
        ["20 reads", report.readMs],
        ["Jump", report.jumpMs],
        ["New baseline", report.acceptMs],
      ];
    case "worksheet.addresses":
      return [
        ["Setup", report.setupMs],
        ["Resolved destinations", report.directMs],
        ["Name box", report.boxMs],
      ];
    case "worksheet.sheets":
      return [
        ["Setup", report.setupMs],
        ["Switch before", report.beforeMs],
        ["Add sheet", report.addMs],
        ["Undo", report.undoMs],
        ["Redo", report.redoMs],
        ["Switch after", report.afterMs],
      ];
    case "worksheet.merge":
      return [
        ["Setup", report.setupMs],
        ["Review", report.reviewMs],
        ["Commit", report.commitMs],
        ["Undo", report.undoMs],
        ["Redo", report.redoMs],
        ["Check", report.checkMs],
      ];
    case "worksheet.clear":
      return [
        ["Setup", report.setupMs],
        ["Clear row", report.rowMs],
        ["Clear column", report.clearMs],
        ["Undo column", report.undoMs],
        ["Check", report.checkMs],
      ];
    case "xlsx.pivot-limit":
      return [
        ["Setup and edit", report.setupMs],
        ["Refusal", report.refusalMs],
      ];
    case "xlsx.pivot":
    case "xlsx.table":
      return [
        ["Setup and edit", report.setupMs],
        ["Write", report.writeMs],
        ["Inspect", report.inspectMs],
        ["Reopen", report.openMs],
        ["Recalculate and check", report.checkMs],
      ];
    case "worksheet.table":
      return [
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
      ];
    case "worksheet.pivot":
      return [
        ["Setup", report.setupMs],
        ["Bind", report.bindMs],
        ["Group", report.aggregateMs],
        ["First page", report.firstPageMs],
        ["Filter", report.filterMs],
        ["Edit", report.editMs],
        ["10,000 freshness checks", report.staleMs],
        ["Refresh", report.refreshMs],
        ["Last page", report.lastPageMs],
        ["Jump", report.jumpMs],
        ["Dispose", report.disposeMs],
      ];
    default:
      return [
        ["Setup", report.setupMs],
        ["Open", report.openMs],
        ["Sort", report.sortMs],
        ["Two filters", report.filterMs],
        ["Copy", report.copyMs],
        ["Edit", report.editMs],
        ["Undo", report.undoMs],
        ["Unrelated edit", report.unrelatedMs],
        ["Dispose", report.disposeMs],
      ];
  }
}

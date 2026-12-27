import { useEffect, useRef, useState } from "react";
import { browserEnvironment, downloadJson } from "./browser";
import type {
  CopyPhase,
  CopyWorkload,
  PreservationReport,
} from "./preserve-files";

type Report = PreservationReport & {
  environment: ReturnType<typeof browserEnvironment>;
};
type WorkerFactory =
  typeof import("./preserve-measure-worker.ts?worker&inline").default;
// Vite fetches the worker module on each launch in development. Only
// production builds inline the program in the lazy-loaded chunk.
const readyMessage = import.meta.env.PROD
  ? "Ready for offline runs."
  : "Ready to run. Keep the development server connected.";
const phases: Record<CopyPhase, string> = {
  opening: "Opening the original…",
  first: "Checking the first row…",
  last: "Checking the last row…",
};
const times = [
  ["Apply edit", "editMs"],
  ["Prepare copy", "prepareMs"],
  ["Read original", "decodeMs"],
  ["Compare edits", "compareMs"],
  ["Rewrite and compress", "rewriteMs"],
  ["Verify output", "verifyMs"],
  ["Deliver reply", "deliveryMs"],
  ["Independent check", "checkMs"],
] as const;
function Results({ report }: { report: Report }) {
  return (
    <>
      <p>
        {report.rows.toLocaleString()} rows ·{" "}
        {report.populatedCells.toLocaleString()} cells ·{" "}
        {report.inputBytes.toLocaleString()} original bytes. Each copy removed{" "}
        {report.formulaCells.toLocaleString()} saved results.
      </p>
      <div className="results">
        <table aria-label="Edited file results">
          <thead>
            <tr>
              <th>Measurement</th>
              {report.runs.map((r) => (
                <th key={r.cell}>{r.cell}</th>
              ))}
            </tr>
          </thead>
          <tbody>
            {times.map(([label, field]) => (
              <tr key={field}>
                <td>{label} (ms)</td>
                {report.runs.map((r) => (
                  <td key={r.cell}>{r[field].toFixed(2)}</td>
                ))}
              </tr>
            ))}
            <tr>
              <td>Edited file (bytes)</td>
              {report.runs.map((r) => (
                <td key={r.cell}>{r.candidateBytes.toLocaleString()}</td>
              ))}
            </tr>
            <tr>
              <td>Both files (bytes)</td>
              {report.runs.map((r) => (
                <td key={r.cell}>{r.retainedArchiveBytes.toLocaleString()}</td>
              ))}
            </tr>
          </tbody>
        </table>
      </div>
      <p>
        Prepare copy includes worker startup, input transfer and the stages from
        reading through delivery. The independent check compares every part
        afterwards. File sizes exclude workbook objects and worker memory.
      </p>
      <button
        onClick={() =>
          downloadJson(
            report,
            "xlsx-preserve-" + report.kind + "-" + report.rows,
          )
        }
      >
        Download file report
      </button>
    </>
  );
}

/** Load this diagnostic worker only on demand. In production, both the sample
 * and its nested public XLSX workers are available for offline replays. */
export function PreserveBenchmark({
  busy,
  measuringFile,
  disableView,
}: {
  busy: boolean;
  measuringFile: boolean;
  disableView: (running: boolean) => void;
}) {
  const [rows, setRows] = useState(50000),
    [kind, setKind] = useState<CopyWorkload>("values");
  const [status, show] = useState(""),
    [report, setReport] = useState<Report>();
  const [open, setOpen] = useState(false),
    [Factory, setFactory] = useState<WorkerFactory>();
  const current = useRef<Worker | null>(null);
  function stop() {
    current.current?.terminate();
    current.current = null;
    disableView(false);
  }
  useEffect(() => {
    if (!open || Factory) return;
    let active = true;
    show("Loading file benchmark…");
    void import("./preserve-measure-worker.ts?worker&inline").then(
      ({ default: Build }) => {
        if (!active) return;
        setFactory(() => Build);
        show(readyMessage);
      },
      () => {
        if (active) show("Couldn’t load the benchmark. Reopen to retry.");
      },
    );
    return () => {
      active = false;
    };
  }, [open, Factory]);
  useEffect(
    () => () => {
      current.current?.terminate();
      current.current = null;
    },
    [],
  );
  function reset() {
    setReport(undefined);
    show(readyMessage);
  }
  function cancel() {
    if (!current.current) return;
    stop();
    show("Cancelled. Run again to start fresh.");
  }
  function run() {
    if (!Factory || busy || current.current) return;
    setReport(undefined);
    const environment = browserEnvironment();
    function fail() {
      stop();
      show("File benchmark failed. Try a smaller sample.");
    }
    try {
      const worker = new Factory();
      current.current = worker;
      disableView(true);
      show("Building the sample…");
      worker.onmessage = ({
        data,
      }: {
        data: { step?: CopyPhase; report?: PreservationReport };
      }) => {
        if (worker !== current.current) return;
        if (data.step) show(phases[data.step]);
        else if (data.report) {
          stop();
          setReport({ ...data.report, environment });
          show("Both edits verified.");
        } else fail();
      };
      worker.onerror = worker.onmessageerror = () => {
        if (worker === current.current) fail();
      };
      worker.postMessage({ rows, kind });
    } catch {
      fail();
    }
  }
  return (
    <details
      className="file-benchmark"
      onToggle={(e) => {
        setOpen(e.currentTarget.open);
        if (!e.currentTarget.open) cancel();
      }}
    >
      <summary>Measure edited XLSX copies</summary>
      <div role="group" aria-label="Edited XLSX benchmark">
        <p>
          Change B1 and the last cell in column B to −7 in separate copies of
          the same workbook. Check every file part after each edit.
        </p>
        <fieldset disabled={busy || !Factory}>
          <label>
            XLSX rows
            <select
              value={rows}
              onChange={(e) => {
                setRows(Number(e.target.value));
                reset();
              }}
            >
              <option value="200">200</option>
              <option value="50000">50,000</option>
              <option value="100000">100,000</option>
            </select>
          </label>
          <label>
            Result cells
            <select
              value={kind}
              onChange={(e) => {
                setKind(e.target.value === "formulas" ? "formulas" : "values");
                reset();
              }}
            >
              <option value="values">Numbers</option>
              <option value="formulas">Formulas with saved results</option>
            </select>
          </label>
          <button className="run" onClick={run}>
            Run file benchmark
          </button>
        </fieldset>
        {measuringFile && (
          <button onClick={cancel}>Cancel file benchmark</button>
        )}
        <p role="status">{status}</p>
        {report && <Results report={report} />}
      </div>
    </details>
  );
}

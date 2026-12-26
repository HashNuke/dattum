import { useLayoutEffect, useRef, useState, useSyncExternalStore } from "react";
import { WorksheetGrid } from "@dattam/react";
import { salesTools, queryWorkload } from "./agent-tools";
import { browserEnvironment, downloadJson } from "./bench/browser";

type Sales = ReturnType<typeof salesTools>;
export function AgentTools() {
  const [model, set] = useState<Sales>();
  const [reset, restart] = useState(0);
  useLayoutEffect(() => {
    const tools = salesTools();
    set(tools);
    return () => tools.dispose();
  }, [reset]);
  return model ? (
    <div className="presence">
      <div className="bar">
        <h1>Agent tools</h1>
        <button onClick={() => restart(reset + 1)}>Reset Sales</button>
      </div>
      <SalesView model={model} />
      <Scans />
    </div>
  ) : null;
}
function SalesView({ model }: { model: Sales }) {
  const state = useSyncExternalStore(model.subscribe, model.getSnapshot);
  return (
    <>
      <p>
        Host workbook · revision {state.revision}. Edit Amount directly. These
        amounts are literal values.
      </p>
      <div style={{ overflow: "auto" }}>
        <WorksheetGrid presenter={model.view} rows={5} columns={5} />
      </div>
      <h2>Analyst view</h2>
      <p>Readable fields · {state.fields}</p>
      <label>
        <input
          type="checkbox"
          checked={state.restricted}
          onChange={(e) => model.restrict(e.target.checked)}
        />{" "}
        Hide rows 4 and 5
      </label>
      <div className="agent-actions">
        <button onClick={() => model.run("group")}>Group sales</button>
        <button onClick={() => model.run("detail")}>West details</button>
        <button onClick={() => model.run("read")}>Read rows</button>
        <button disabled={!state.more} onClick={() => model.run("next")}>
          Next page
        </button>
        <button onClick={() => model.run("price")}>Read Price</button>
      </div>
      <div role="status">
        {state.lines.length
          ? state.lines.map((s, i) => <div key={i}>{s}</div>)
          : "Run a query to inspect the committed values."}
      </div>
    </>
  );
}
function Scans() {
  const current = useRef<AbortController | null>(null);
  const [rows, setRows] = useState<50000 | 100000>(50000);
  const [status, setStatus] = useState("");
  const [report, setReport] = useState<
    Awaited<ReturnType<typeof queryWorkload>> & {
      environment: ReturnType<typeof browserEnvironment>;
    }
  >();
  useLayoutEffect(
    () => () => {
      current.current?.abort();
      current.current = null;
    },
    [],
  );
  async function run() {
    current.current?.abort();
    const controller = new AbortController();
    const environment = browserEnvironment();
    current.current = controller;
    setReport(undefined);
    setStatus("Scanning…");
    try {
      await new Promise((resolve) => setTimeout(resolve, 50));
      const data = await queryWorkload(rows, controller.signal);
      if (current.current === controller) {
        setReport({ ...data, environment });
        setStatus("");
      }
    } catch (error) {
      if (current.current === controller)
        setStatus(error instanceof Error ? error.message : "Failed");
    } finally {
      if (current.current === controller) current.current = null;
    }
  }
  return (
    <>
      <h2>Group query benchmark</h2>
      <p>
        Compare direct scans on a separate Sales fixture. Timings include
        scheduling and exclude setup.
      </p>
      <div className="agent-actions">
        <label>
          Scan rows{" "}
          <select
            value={rows}
            onChange={(e) => {
              current.current?.abort();
              current.current = null;
              setStatus("");
              setReport(undefined);
              setRows(Number(e.target.value) as typeof rows);
            }}
          >
            <option value="50000">50,000</option>
            <option value="100000">100,000</option>
          </select>
        </label>
        <button onClick={run}>Run scans</button>
        <button
          disabled={status !== "Scanning…"}
          onClick={() => current.current?.abort()}
        >
          Cancel scans
        </button>
        {report && (
          <button onClick={() => downloadJson(report, "query-group")}>
            Download scans
          </button>
        )}
      </div>
      <div role="status">{status}</div>
      {report && (
        <div data-report={report.rows}>
          {report.runs.map((r) => (
            <p key={r.phase}>
              {r.phase} · revision {r.revision} · {r.elapsedMs.toFixed(1)} ms ·{" "}
              {r.scanned} scanned · {r.output} groups ·{" "}
              {r.truncated ? "truncated" : "complete"} · East {r.east} · West{" "}
              {r.west}
            </p>
          ))}
        </div>
      )}
    </>
  );
}

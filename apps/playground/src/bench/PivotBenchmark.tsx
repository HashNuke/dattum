import { useEffect, useRef, useState } from "react";
import { browserEnvironment, downloadJson } from "./browser";
import type { pivotRun } from "./pivot";
type Run = ReturnType<typeof pivotRun>;
export function PivotBenchmark() {
  const [rows, set] = useState(50000),
    [status, report] = useState(""),
    [runs, show] = useState<Run[]>([]);
  const worker = useRef<Worker | null>(null);
  function stop() {
    worker.current?.terminate();
    worker.current = null;
  }
  useEffect(() => stop, []);
  function run() {
    show([]);
    report("Running");
    const w = new Worker(new URL("./pivot-worker.ts", import.meta.url), {
      type: "module",
    });
    worker.current = w;
    w.onerror = () => {
      if (worker.current === w) {
        stop();
        report("Benchmark failed");
      }
    };
    w.onmessage = ({ data }: { data: Run }) => {
      if (worker.current !== w) return;
      show((previous) => [...previous, data]);
      if (data.regions === 4) w.postMessage({ rows, regions: 2048 });
      else {
        stop();
        report("Both totals verified");
      }
    };
    w.postMessage({ rows, regions: 4 });
  }
  const busy = status === "Running";
  return (
    <details>
      <summary>Measure pivot refresh</summary>
      <div className="agent-actions">
        <label>
          Benchmark rows{" "}
          <select
            disabled={busy}
            value={rows}
            onChange={(e) => {
              set(Number(e.target.value));
              report("");
              show([]);
            }}
          >
            <option>50000</option>
            <option>100000</option>
          </select>
        </label>
        <button disabled={busy} onClick={run}>
          Run pivot benchmark
        </button>
        {busy && (
          <button
            onClick={() => {
              stop();
              report("Benchmark cancelled");
            }}
          >
            Cancel benchmark
          </button>
        )}
        {runs.length === 2 && (
          <button
            onClick={() =>
              downloadJson(
                { environment: browserEnvironment(), runs },
                "pivot-refresh",
              )
            }
          >
            Download results
          </button>
        )}
        <span role="status">{status}</span>
      </div>
      {runs.map((r) => (
        <p data-pivot-run key={r.regions}>
          {r.rows} rows · {r.initialGroups} initial groups · {r.refreshGroups}{" "}
          refresh groups · {r.initialMs.toFixed(1)} ms initial ·{" "}
          {r.filterMs.toFixed(1)} ms filter · {r.filtered} Tea rows ·{" "}
          {r.changed} group changed · {r.refreshMs.toFixed(1)} ms refresh ·
          total {r.total}
        </p>
      ))}
    </details>
  );
}

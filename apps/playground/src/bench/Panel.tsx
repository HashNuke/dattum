import { FormulaChecks } from "./FormulaChecks";
import { LargeSheets } from "./LargeSheets";
import { useEffect, useRef, useState } from "react";
import { run, reportsSchema, type Options, type Report } from "./runner";
import { names } from "./scenarios";
import "./panel.css";

import { browserEnvironment, downloadJson } from "./browser";
import { Comparison } from "./Comparison";

import { CompareReports } from "./CompareReports";
export function BenchmarkPanel() {
  const panels = {
    Core: CorePanel,
    Presentation: Comparison,
    "Large sheets": LargeSheets,
    "Excel compatibility": FormulaChecks,
    "Compare reports": CompareReports,
  };
  const [tab, setTab] = useState<keyof typeof panels>(
    location.hash === "#excel" ? "Excel compatibility" : "Core",
  );
  const Active = panels[tab];
  return (
    <>
      <div className="bench-tabs">
        {(Object.keys(panels) as (keyof typeof panels)[]).map((name) => (
          <button
            key={name}
            aria-pressed={tab === name}
            onClick={() => setTab(name)}
          >
            {name}
          </button>
        ))}
      </div>
      <Active />
    </>
  );
}
/** A headless replay control. Generated fixture rows never enter the rendered editor. */
function CorePanel() {
  const [mode, setMode] = useState<Options["mode"]>("spreadsheet");
  const [scenario, setScenario] = useState<Options["scenario"]>("all");
  const [rows, setRows] = useState(200);
  const [seed, setSeed] = useState("42");
  const [progress, setProgress] = useState("");
  const [error, setError] = useState("");
  const [report, setReport] = useState<Report>();
  const pending = useRef<AbortController | null>(null);
  useEffect(
    () => () => {
      pending.current?.abort();
      pending.current = null;
    },
    [],
  );
  async function start() {
    if (pending.current) return;
    const controller = new AbortController();
    pending.current = controller;
    setProgress("Preparing fixture");
    setReport(undefined);
    setError("");
    try {
      const next = await run(
        { mode, scenario, rows, seed: Number(seed), warmups: 5, samples: 30 },
        browserEnvironment(),
        {
          signal: controller.signal,
          progress: (count, total) =>
            setProgress(count + " / " + total + " batches"),
          yieldControl: () => new Promise((resolve) => setTimeout(resolve, 0)),
        },
      );
      if (pending.current === controller) setReport(next);
    } catch (e) {
      if (pending.current === controller) setError(String(e));
    } finally {
      if (pending.current === controller) {
        pending.current = null;
        setProgress("");
      }
    }
  }
  return (
    <div className="bench">
      <h1>Core benchmarks</h1>
      <p>
        Measure editor operations on the main thread. Timings exclude rendering
        and verification.
      </p>
      <form
        onChange={() => {
          setReport(undefined);
          setError("");
        }}
        onSubmit={(e) => {
          e.preventDefault();
          void start();
        }}
      >
        <fieldset disabled={!!progress}>
          <label>
            Editor
            <select
              aria-label="Editor"
              value={mode}
              onChange={(e) => {
                setMode(e.target.value as Options["mode"]);
                if (scenario === "table.sort") setScenario("all");
              }}
            >
              <option value="spreadsheet">Spreadsheet</option>
              <option value="table">Data grid</option>
            </select>
          </label>
          <label>
            Scenario
            <select
              aria-label="Scenario"
              value={scenario}
              onChange={(e) =>
                setScenario(e.target.value as Options["scenario"])
              }
            >
              <option value="all">All scenarios</option>
              {names
                .filter((name) => mode === "table" || name !== "table.sort")
                .map((name) => (
                  <option key={name}>{name}</option>
                ))}
            </select>
          </label>
          <label>
            Rows
            <select
              aria-label="Rows"
              value={rows}
              onChange={(e) => setRows(Number(e.target.value))}
            >
              <option value="200">200</option>
              <option value="50000">50,000 · CLI</option>
              <option value="100000">100,000 · CLI</option>
            </select>
          </label>
          <label>
            Seed
            <input
              type="number"
              required
              min={0}
              max={4294967295}
              value={seed}
              onChange={(e) => setSeed(e.target.value)}
            />
          </label>
          <button className="run">Run benchmark</button>
        </fieldset>
        {progress && (
          <button type="button" onClick={() => pending.current?.abort()}>
            Cancel
          </button>
        )}
      </form>
      {rows > 200 && (
        <p>
          Large fixtures run in the CLI to keep the page responsive.{" "}
          <code>
            npm run bench -- --rows {rows} --mode {mode} --seed {seed}{" "}
            --scenario {scenario}
          </code>
        </p>
      )}
      {error && <p role="alert">{error}</p>}
      <div role="status">
        {progress ||
          (report
            ? report.cases.some((c) => c.status !== "passed")
              ? "Review results"
              : "All checks passed"
            : "5 warmups and 30 measured samples per case")}
      </div>
      {report && (
        <>
          <div className="report">
            <strong>
              {report.options.mode} · {report.options.rows} rows · seed{" "}
              {report.options.seed}
            </strong>
            <button
              onClick={() =>
                downloadJson(
                  reportsSchema.parse([report]),
                  "dattum-" + report.options.mode + "-" + report.options.seed,
                )
              }
            >
              Download JSON
            </button>
          </div>
          <div className="results">
            <table>
              <thead>
                <tr>
                  {[
                    "Scenario",
                    "Listeners",
                    "Batch size",
                    "Samples",
                    "Median (ms)",
                    "p95 (ms)",
                    "Check",
                  ].map((t) => (
                    <th key={t}>{t}</th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {report.cases.map((c) => (
                  <tr key={c.name + c.listeners}>
                    <td>{c.name}</td>
                    <td>{c.listeners}</td>
                    <td>{c.operations}</td>
                    <td>{c.durationsMs.length}</td>
                    <td>{c.medianMs?.toFixed(4) ?? "—"}</td>
                    <td>{c.p95Ms?.toFixed(4) ?? "—"}</td>
                    <td>
                      {c.status}
                      {c.reason && " · " + c.reason}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          <p>
            Each batch is checked against expected values, selection and
            listener counts. Very short batches may fall below the browser timer
            resolution.
          </p>
        </>
      )}
    </div>
  );
}

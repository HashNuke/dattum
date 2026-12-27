import { useEffect, useRef, useState } from "react";
import { flushSync } from "react-dom";
import { createSpreadsheet, createWorkbookPresenter } from "@dattum/core";
import { WorkbookView, type SheetSession } from "../WorkbookPanel";
import { PreserveBenchmark } from "./PreserveBenchmark";
import { stock } from "./stock";
import { browserEnvironment, downloadJson } from "./browser";
import { metrics, type ViewReport } from "./compare";
import { summary } from "./runner";
import { replayView } from "./view-run";

export function LargeSheets() {
  const [rows, setRows] = useState<200 | ViewReport["rows"]>(50000);
  const [inspector, show] = useState(true);
  const [preset, setPreset] = useState<ViewReport["preset"]>("smoke");
  const [session, setSession] = useState<SheetSession>();
  const [report, setReport] = useState<ViewReport>();
  const [status, update] = useState("");
  const [busy, setBusy] = useState(false);
  const [measuringFile, setMeasuringFile] = useState(false);
  const host = useRef<HTMLDivElement>(null);
  const pending = useRef<AbortController | null>(null);
  useEffect(() => () => session?.presenter.dispose(), [session]);
  useEffect(
    () => () => {
      pending.current?.abort();
      pending.current = null;
    },
    [],
  );
  async function load(run: boolean) {
    if (pending.current) return;
    const job = new AbortController();
    pending.current = job;
    setBusy(true);
    setReport(undefined);
    update("Preparing Stock…");
    const timeout = setTimeout(
      () => job.abort(new Error("Replay timed out")),
      120000,
    );
    function escape(event: KeyboardEvent) {
      if (event.key === "Escape") job.abort();
    }
    window.addEventListener("keydown", escape);
    let data: ViewReport | undefined;
    try {
      await new Promise((resolve) => setTimeout(resolve, 0));
      job.signal.throwIfAborted();
      const { workbook, inputDigest } = stock(rows);
      const started = performance.now();
      const editor = createSpreadsheet({ workbook });
      const next = {
        name: "Stock",
        started,
        presenter: createWorkbookPresenter(editor),
        scroll: new Map<string, [number, number]>(),
      };
      flushSync(() => setSession(next));
      // The small manual sample is outside the comparable report schema.
      if (!run || rows === 200) {
        update("Ready. Go to AZ" + (rows - 1) + " to edit the sample.");
        return;
      }
      data = {
        scenario: "view.scroll",
        version: 1,
        fixture: "stock-wide-v1",
        inputDigest,
        seed: 42,
        rows,
        columns: 52,
        inspector,
        preset,
        source: import.meta.env.PROD ? "production" : "development",
        environment: browserEnvironment(),
        status: "failed",
        mounted: 0,
        bound: 0,
        gridWidth: 0,
        gridHeight: 0,
        inspectorNodes: 0,
        peakMemoryBytes: null,
        digest: "",
        timings: {},
      };
      await replayView(host.current!, next, editor, data, job.signal, update);
      update(
        "Replay passed · " +
          data.mounted +
          " of " +
          data.bound +
          " cells mounted at peak · " +
          data.inspectorNodes +
          " inspector nodes",
      );
    } catch (error) {
      if (pending.current !== job) return;
      const cancelled =
        job.signal.aborted && job.signal.reason?.name === "AbortError";
      const message = cancelled ? "Replay cancelled" : String(error);
      update(message);
      if (data) {
        data.status = cancelled ? "cancelled" : "failed";
        data.error = message;
      }
    } finally {
      clearTimeout(timeout);
      window.removeEventListener("keydown", escape);
      if (pending.current === job) {
        setReport(data);
        setBusy(false);
        pending.current = null;
      }
    }
  }
  return (
    <>
      <div className="bench">
        <h1>Large sheets</h1>
        <p>
          Load a fresh sheet for manual edits or replay a jump to column AZ, an
          edit and a scroll back to A1. Each run replaces your sample.
        </p>
        <div className="report">
          <fieldset disabled={busy || measuringFile}>
            <label>
              Rows
              <select
                value={rows}
                onChange={(e) => {
                  const next = Number(e.target.value);
                  if (next !== 200 && next !== 50000 && next !== 100000) return;
                  setRows(next);
                  setSession(undefined);
                  setReport(undefined);
                  update("");
                }}
              >
                <option value="200">200 · manual only</option>
                <option value="50000">50,000</option>
                <option value="100000">100,000</option>
              </select>
            </label>
            <label>
              Inspector
              <input
                type="checkbox"
                checked={inspector}
                onChange={(e) => {
                  show(e.target.checked);
                  setReport(undefined);
                  update("");
                }}
              />
            </label>
            <label>
              Preset
              <select
                disabled={rows === 200}
                value={preset}
                onChange={(e) => {
                  setPreset(
                    e.target.value === "standard" ? "standard" : "smoke",
                  );
                  setReport(undefined);
                  update("");
                }}
              >
                <option value="smoke">Smoke</option>
                <option value="standard">Standard</option>
              </select>
            </label>
            <button onClick={() => load(false)}>Load sheet</button>
            <button
              className="run"
              disabled={rows === 200}
              onClick={() => load(true)}
            >
              Run benchmark
            </button>
          </fieldset>
          {busy && (
            <button onClick={() => pending.current?.abort()}>Cancel</button>
          )}
          {report && (
            <button onClick={() => downloadJson(report, "view-" + rows)}>
              Download JSON
            </button>
          )}
        </div>
        <p role="status">{status}</p>
        {report?.status === "passed" && (
          <div className="results">
            <table>
              <thead>
                <tr>
                  <th>Stage</th>
                  <th>Samples</th>
                  <th>Median ms</th>
                  <th>p95 ms</th>
                </tr>
              </thead>
              <tbody>
                {metrics.map((m) => {
                  const values = report.timings[m]!;
                  const s = summary(values);
                  return (
                    <tr key={m}>
                      <td>{m}</td>
                      <td>{values.length}</td>
                      <td>{s.medianMs?.toFixed(2)}</td>
                      <td>{s.p95Ms?.toFixed(2) ?? "—"}</td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        )}
        <PreserveBenchmark
          measuringFile={measuringFile}
          busy={busy || measuringFile}
          disableView={setMeasuringFile}
        />
      </div>
      <div
        ref={host}
        onKeyDownCapture={(e) => {
          if (busy && e.isTrusted) {
            e.preventDefault();
            e.stopPropagation();
            if (e.key === "Escape") pending.current?.abort();
          }
        }}
        style={busy ? { pointerEvents: "none" } : undefined}
      >
        {session && (
          <WorkbookView
            key={session.started}
            session={session}
            inspector={inspector}
          />
        )}
      </div>
    </>
  );
}

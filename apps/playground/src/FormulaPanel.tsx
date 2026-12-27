import type { insertPairWorkload } from "./bench/worksheet-lines";
import type { traceWorkload } from "./bench/trace";
import { DeveloperDetails } from "./DeveloperDetails";
import { TransformPanel } from "./TransformPanel";
import type { insertionWorkload } from "./transform-model";
import { DependencyPanel } from "./DependencyPanel";
import type { dependencyWorkload } from "./dependency-model";
import { useLayoutEffect, useRef, useState, useSyncExternalStore } from "react";
import { WorksheetGrid } from "@dattum/react";
import { formulaModel, type calculateWorkload } from "./formulas";
import { browserEnvironment, downloadJson } from "./bench/browser";
type Model = ReturnType<typeof formulaModel>;
export function FormulaPanel() {
  const [session, set] = useState<{ model: Model; generation: number }>();
  const [mode, toggle] = useState("calculate");
  const [reset, restart] = useState(0);
  useLayoutEffect(() => {
    const instance = formulaModel();
    set({ model: instance, generation: reset });
    return () => instance.dispose();
  }, [reset]);
  return (
    <div className="presence">
      <div className="bar">
        <h1>Sales</h1>
        <button onClick={() => restart(reset + 1)}>Reset formulas</button>
      </div>
      <div className="agent-actions">
        <button
          aria-pressed={mode === "calculate"}
          onClick={() => toggle("calculate")}
        >
          Calculation
        </button>
        <button aria-pressed={mode === "trace"} onClick={() => toggle("trace")}>
          Dependencies
        </button>
        <button aria-pressed={mode === "edit"} onClick={() => toggle("edit")}>
          Reference edits
        </button>
      </div>
      <div hidden={mode !== "calculate"}>
        {session && <Sales key={session.generation} model={session.model} />}
      </div>
      <div hidden={mode !== "trace"}>
        <DependencyPanel key={reset} />
      </div>
      <div hidden={mode !== "edit"}>
        <TransformPanel key={reset} />
      </div>
      <DeveloperDetails>
        {session && <Stats model={session.model} />}
        <Bench />
      </DeveloperDetails>
    </div>
  );
}
function Sales({ model }: { model: Model }) {
  const state = useSyncExternalStore(model.subscribe, model.getSnapshot);
  return (
    <>
      <p>
        Change Units in C2 to 4. Check the amount in E2 and the total in E6.
      </p>
      <form
        className="agent-actions"
        onSubmit={(e) => {
          e.preventDefault();
          model.save(String(new FormData(e.currentTarget).get("source")));
        }}
      >
        <strong style={{ overflowWrap: "anywhere" }}>
          {state.address} · {state.result}
        </strong>
        <input
          key={state.address + ":" + state.revision}
          aria-label="Formula source"
          disabled={state.busy}
          name="source"
          onChange={model.clearPreview}
          placeholder="=SUM(E2:E5)"
          defaultValue={state.source}
        />
        <button disabled={state.busy}>Save formula</button>
        <button
          type="button"
          disabled={state.busy}
          onClick={(event) => {
            const form = event.currentTarget.form;
            if (form) model.preview(String(new FormData(form).get("source")));
          }}
        >
          Preview formula
        </button>
      </form>
      {state.preview && (
        <p role="status" data-expression>
          {state.preview}
        </p>
      )}
      {state.error && <p role="alert">{state.error}</p>}
      <div style={{ overflow: "auto" }}>
        <WorksheetGrid presenter={model.view} rows={6} columns={6} />
      </div>
      <div className="agent-actions">
        <button disabled={state.busy} onClick={model.units}>
          Set C2 to 4
        </button>
        <button disabled={state.busy} onClick={model.copy}>
          Copy F2 down
        </button>
        <button disabled={state.busy} onClick={model.cycle}>
          Introduce cycle
        </button>
      </div>
    </>
  );
}
function Stats({ model }: { model: Model }) {
  const state = useSyncExternalStore(model.subscribe, model.getSnapshot);
  return (
    <p>
      Revision {state.revision} · {state.stats.evaluated} of{" "}
      {state.stats.formulas} formulas evaluated on the last change
    </p>
  );
}
type Report = ReturnType<
  | typeof traceWorkload
  | typeof calculateWorkload
  | typeof dependencyWorkload
  | typeof insertionWorkload
  | typeof insertPairWorkload
> & {
  environment: ReturnType<typeof browserEnvironment>;
};
function Bench() {
  const [rows, size] = useState(50000),
    [mode, choose] = useState("chain"),
    [report, set] = useState<Report>(),
    [status, say] = useState("");
  const ref = useRef<Worker | null>(null);
  useLayoutEffect(
    () => () => {
      ref.current?.terminate();
      ref.current = null;
    },
    [],
  );
  function clear(message = "") {
    ref.current?.terminate();
    ref.current = null;
    set(undefined);
    say(message);
  }
  function run() {
    clear("Calculating…");
    try {
      const worker = new Worker(
        new URL("./formula-worker.ts", import.meta.url),
        { type: "module" },
      );
      ref.current = worker;
      const environment = browserEnvironment();
      worker.onmessage = ({ data }) => {
        if (worker === ref.current) {
          clear();
          set({ ...data, environment });
        }
      };
      worker.onerror = () => {
        if (worker === ref.current) clear("Calculation failed");
      };
      worker.postMessage({ rows, mode });
    } catch {
      clear("Worker unavailable");
    }
  }
  return (
    <>
      <h2>Calculation benchmark</h2>
      <p>
        {mode === "deletePair"
          ? "Remove rows 2 and 3. Check that the total drops by 5. Undo, redo and change the new A2 from 4 to 11. The second sheet should gain 7."
          : mode === "insertPair"
            ? "Insert two rows inside a SUM. Undo, redo and enter 7 in the first new row. The total on a second sheet must increase by 7."
            : mode === "trace"
              ? "Trace one address and a whole column. Review a replacement, apply it, query again and undo. Timing starts after the initial calculation."
              : mode === "insert"
                ? "Insertion measures preview and commit separately on fresh sheets for three positions."
                : mode === "lookup"
                  ? "Index timing excludes the first calculation. Refresh includes the first lookup after the observed address changes."
                  : mode === "unary"
                    ? "Change the text 01 to 02. Every formula passes it to the next cell. The final result should still read 02."
                    : "Run a separate worksheet in a worker. Build includes the first calculation. Edit includes invalidation and recalculation."}
      </p>
      <div className="agent-actions">
        <label>
          Formula rows{" "}
          <select
            value={rows}
            onChange={(e) => {
              clear();
              size(Number(e.target.value));
            }}
          >
            <option value="50000">50,000</option>
            <option value="100000">100,000</option>
          </select>
        </label>
        <label>
          Formula workload{" "}
          <select
            value={mode}
            onChange={(e) => {
              clear();
              choose(e.target.value);
            }}
          >
            <option value="insert">Row insertion</option>
            <option value="insertPair">Insert two rows and recalculate</option>
            <option value="deletePair">Delete two rows and recalculate</option>
            <option value="trace">Trace and replace</option>
            <option value="lookup">Dependency lookup</option>
            <option value="chain">Chain</option>
            <option value="unary">Unary plus chain</option>
            <option value="fanout">Fan-out</option>
            <option value="independent">Independent</option>
          </select>
        </label>
        <button onClick={run}>Run calculation</button>
        <button
          disabled={status !== "Calculating…"}
          onClick={() => clear("Cancelled")}
        >
          Cancel calculation
        </button>
        {report && (
          <button onClick={() => downloadJson(report, report.scenario)}>
            Download calculation
          </button>
        )}
      </div>
      <div role="status">{status}</div>
      {report && "pointP95Ms" in report && (
        <p data-scenario={report.scenario} data-size={report.rows}>
          {report.rows} rows · {report.formulas} formulas · first query{" "}
          {report.indexMs.toFixed(2)} ms · point p95{" "}
          {report.pointP95Ms.toFixed(2)} ms · {report.pageSize} column matches{" "}
          {report.columnMs.toFixed(2)} ms · review {report.reviewMs.toFixed(2)}{" "}
          ms · apply {report.applyMs.toFixed(2)} ms · refresh{" "}
          {report.refreshMs.toFixed(2)} ms · undo {report.undoMs.toFixed(2)} ms
          · B1 restored to {report.restored}
        </p>
      )}
      {report && "recalculated" in report && (
        <p data-scenario={report.scenario} data-size={report.rows}>
          {report.removed > 0 ? report.removed + " removed · " : ""}
          {report.moved} moved cells · {report.formulas} formulas ·{" "}
          {report.previewMs.toFixed(1)} ms preview ·{" "}
          {report.commitMs.toFixed(1)} ms commit · {report.undoMs.toFixed(1)} ms
          undo · {report.redoMs.toFixed(1)} ms redo · {report.editMs.toFixed(1)}{" "}
          ms edit · total {report.total} → {report.recalculated}
        </p>
      )}
      {report && "measurements" in report && (
        <div data-scenario={report.scenario} data-size={report.rows}>
          {report.measurements.map((m) => (
            <p key={m.before}>
              Before row {m.before + 1} · {m.moved} moved ·{" "}
              {m.previewMs.toFixed(1)} ms preview · {m.commitMs.toFixed(1)} ms
              commit
            </p>
          ))}
        </div>
      )}
      {report && "whole" in report && (
        <p data-scenario={report.scenario} data-size={report.rows}>
          Index and first point {report.buildMs.toFixed(2)} ms · point{" "}
          {report.pointMs.toFixed(2)} ms · rectangle{" "}
          {report.rectangleMs.toFixed(2)} ms · first column page{" "}
          {report.firstPageMs.toFixed(2)} ms · all {report.whole} matches{" "}
          {report.enumerateMs.toFixed(2)} ms · retarget{" "}
          {report.editMs.toFixed(2)} ms · refresh {report.refreshMs.toFixed(2)}{" "}
          ms
        </p>
      )}
      {report && "evaluated" in report && (
        <p data-scenario={report.scenario} data-size={report.rows}>
          {report.scenario} · {report.rows} rows · {report.buildMs.toFixed(1)}{" "}
          ms build · {report.editMs.toFixed(1)} ms edit · {report.evaluated}{" "}
          evaluated · result {report.result}
        </p>
      )}
    </>
  );
}

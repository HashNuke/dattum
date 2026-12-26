import { useEffect, useRef, useState } from "react";
import { browserEnvironment, downloadJson } from "./browser";
import { mountPath } from "./mount-path";
import { paths, replay, steps, type Path, type Replay } from "./replay";

const presets = {
  smoke: { samples: 1, warmups: 0 },
  standard: { samples: 30, warmups: 5 },
};

/** Verify warmups too, but keep only measured samples in the export. */
export async function comparePaths(
  selected: readonly Path[],
  samples: number,
  warmups: number,
  signal: AbortSignal,
  progress: (done: number) => void,
  run: (path: Path) => Promise<Replay>,
) {
  const results: Replay[] = [];
  const report = {
    scenario: "presentation.replay",
    version: 1,
    environment: browserEnvironment(),
    rows: 200,
    seed: 42,
    paths: selected,
    samples,
    warmups,
    results,
  };
  let context = "";
  let first: Replay | undefined,
    done = 0;
  try {
    for (const path of selected) {
      for (let i = -warmups; i < samples; i++) {
        signal.throwIfAborted();
        context =
          path +
          " " +
          (i < 0 ? "warmup " + (i + warmups + 1) : "sample " + (i + 1));
        const sample = await run(path);
        first ??= sample;
        if (
          sample.path !== path ||
          sample.digest !== first.digest ||
          sample.inputDigest !== first.inputDigest
        )
          throw Error(
            "Path or digest mismatch for " +
              sample.path +
              " with " +
              sample.inputDigest +
              " → " +
              sample.digest,
          );
        if (i >= 0) results.push(sample);
        progress(++done);
        signal.throwIfAborted();
      }
    }
    return { ...report, status: "passed", error: undefined };
  } catch (error) {
    return {
      ...report,
      status: signal.aborted ? "cancelled" : "failed",
      error: signal.aborted ? undefined : context + " · " + String(error),
    };
  }
}
type Report = Awaited<ReturnType<typeof comparePaths>>;
function median(values: (number | null)[]) {
  const sorted = values.filter((x) => x !== null).sort((a, b) => a - b);
  const i = Math.floor(sorted.length / 2);
  if (!sorted.length) return "—";
  const value = (sorted[i] + sorted[sorted.length - i - 1]) / 2;
  return value === 0 ? "Below resolution" : value.toFixed(3);
}
function Results({ report }: { report: Report }) {
  const groups = report.paths
    .map((path) => report.results.filter((r) => r.path === path))
    .filter((group) => group.length);
  const [step, setStep] = useState<(typeof steps)[number]>("commit");
  if (!groups.length) return null;
  const metrics = [
    "dispatchMs",
    "modelMs",
    "presenterMs",
    "domMs",
    "frameMs",
  ] as const;
  return (
    <>
      <div className="report">
        <label>
          Action
          <select
            value={step}
            onChange={(e) => setStep(e.target.value as typeof step)}
          >
            {steps.map((s) => (
              <option key={s}>{s}</option>
            ))}
          </select>
        </label>
        <span>Median elapsed time in milliseconds</span>
      </div>
      <div className="results">
        <table>
          <thead>
            <tr>
              <th>Observation</th>
              {groups.map(([r]) => (
                <th key={r.path}>{r.path}</th>
              ))}
            </tr>
          </thead>
          <tbody>
            <tr>
              <td>Samples</td>
              {groups.map((g) => (
                <td key={g[0].path}>{g.length}</td>
              ))}
            </tr>
            {(["setupMs", "mountMs", ...metrics, "disposeMs"] as const).map(
              (key) => (
                <tr key={key}>
                  <td>{key.slice(0, -2)}</td>
                  {groups.map((g) => (
                    <td key={g[0].path}>
                      {median(
                        g.map((r) =>
                          key === "setupMs" ||
                          key === "mountMs" ||
                          key === "disposeMs"
                            ? r[key]
                            : r.stages[step][key],
                        ),
                      )}
                    </td>
                  ))}
                </tr>
              ),
            )}
            {(
              [
                "publications",
                "emissions",
                "mountedCells",
                "focus",
                "leakedCallbacks",
                "digest",
              ] as const
            ).map((key) => (
              <tr key={key}>
                <td>{key}</td>
                {groups.map(([r]) => (
                  <td key={r.path}>{r[key] ?? "—"}</td>
                ))}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      <p>
        Action timings start at dispatch. Frame measures the next animation
        callback. A dash means no observation applies.
      </p>
    </>
  );
}

function frame(signal: AbortSignal) {
  return new Promise<void>((resolve, reject) => {
    signal.throwIfAborted();
    const cleanup = () => {
      clearTimeout(timer);
      cancelAnimationFrame(id);
      signal.removeEventListener("abort", abort);
    };
    const abort = () => {
      cleanup();
      reject(signal.reason);
    };
    const timer = setTimeout(() => {
      cleanup();
      reject(Error("Frame timeout. Keep the tab visible."));
    }, 5000);
    const id = requestAnimationFrame(() => {
      cleanup();
      resolve();
    });
    signal.addEventListener("abort", abort, { once: true });
  });
}

/** Each timed view mounts into an isolated fixture beneath the controls. */
export function Comparison() {
  const [path, setPath] = useState<Path | "all">("all");
  const [preset, setPreset] = useState<keyof typeof presets>("smoke");
  const [report, setReport] = useState<Report>();
  const [done, setDone] = useState<number>();
  const pending = useRef<AbortController | null>(null);
  const host = useRef<HTMLDivElement>(null);
  useEffect(
    () => () => {
      pending.current?.abort();
      pending.current = null;
    },
    [],
  );
  useEffect(() => {
    // Replayed Escape cancels a draft. Physical Escape stops the entire comparison.
    function cancel(event: KeyboardEvent) {
      if (event.isTrusted && event.key === "Escape" && pending.current) {
        event.stopPropagation();
        event.preventDefault();
        pending.current.abort();
      }
    }
    window.addEventListener("keydown", cancel, true);
    return () => window.removeEventListener("keydown", cancel, true);
  }, []);
  const selected = path === "all" ? paths : [path];
  const { samples, warmups } = presets[preset];
  async function start() {
    if (pending.current) return;
    const controller = new AbortController();
    pending.current = controller;
    setReport(undefined);
    setDone(0);
    const mount = mountPath(host.current!, () => frame(controller.signal));
    const next = await comparePaths(
      selected,
      samples,
      warmups,
      controller.signal,
      setDone,
      async (p) => {
        await new Promise((resolve) => setTimeout(resolve, 0));
        controller.signal.throwIfAborted();
        return replay(p, mount);
      },
    );
    if (pending.current === controller) {
      pending.current = null;
      setDone(undefined);
      setReport(next);
    }
  }
  return (
    <div className="bench">
      <h1>Presentation comparison</h1>
      <p>
        Select, edit, commit, cancel and sort the same 200 records. Keep this
        tab visible while the grid runs. Press Escape to stop.
      </p>
      <div className="report">
        <fieldset disabled={done !== undefined}>
          <label>
            Path
            <select
              aria-label="Path"
              value={path}
              onChange={(e) => {
                setReport(undefined);
                setPath(e.target.value as typeof path);
              }}
            >
              {["all", ...paths].map((k) => (
                <option key={k}>{k}</option>
              ))}
            </select>
          </label>
          <label>
            Preset
            <select
              aria-label="Preset"
              value={preset}
              onChange={(e) => {
                setReport(undefined);
                setPreset(e.target.value as typeof preset);
              }}
            >
              <option value="smoke">Smoke · 1 sample</option>
              <option value="standard">
                Standard · 5 warmups + 30 samples
              </option>
            </select>
          </label>
          <button className="run" onClick={start}>
            Run comparison
          </button>
        </fieldset>
        {done !== undefined && (
          <button
            onMouseDown={(e) => e.preventDefault()}
            onClick={() => pending.current?.abort()}
          >
            Cancel
          </button>
        )}
        {report && (
          <button onClick={() => downloadJson(report, "dattam-presentation")}>
            Download JSON
          </button>
        )}
      </div>
      <div role="status">
        {done !== undefined
          ? done + " / " + selected.length * (samples + warmups) + " runs"
          : report?.status}
      </div>
      {report?.error && <p role="alert">{report.error}</p>}
      <div className="replay-host" ref={host} />
      {report && <Results report={report} />}
    </div>
  );
}

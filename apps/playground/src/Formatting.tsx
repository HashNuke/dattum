import { DataMeasurements } from "./DataMeasurements";
import { DeveloperDetails } from "./DeveloperDetails";
import { FormattedCopy } from "./FormattedCopy";
import { useLayoutEffect, useRef, useState, useSyncExternalStore } from "react";
import { numberFormats, type CellAppearance } from "@dattam/core";
import { WorksheetGrid } from "@dattam/react";
import { mountWorksheet } from "@dattam/dom";
import { formatDemo, formatWorkload } from "./formatting";

export function Formatting() {
  const [system, setSystem] = useState<1900 | 1904>(1900),
    [generation, reset] = useState(0);
  const [session, set] = useState<{
    demo: ReturnType<typeof formatDemo>;
    key: string;
  }>();
  useLayoutEffect(() => {
    const demo = formatDemo(system);
    set({ demo, key: system + "-" + generation });
    return demo.dispose;
  }, [system, generation]);
  return (
    <>
      <div className="bar">
        <h1>Sales</h1>
        <button onClick={() => reset((x) => x + 1)}>Reset sample</button>
      </div>
      {session && <Example key={session.key} demo={session.demo} />}
      <DeveloperDetails>
        <div className="agent-actions">
          {session && <Revision demo={session.demo} />}
          <label>
            Date system{" "}
            <select
              value={system}
              onChange={(e) =>
                setSystem(e.target.value === "1904" ? 1904 : 1900)
              }
            >
              <option>1900</option>
              <option>1904</option>
            </select>
          </label>
          <span>Changing the date system resets the sample.</span>
        </div>
        <Measure />
        <DataMeasurements kind="clear" />
        <DataMeasurements kind="merge" />
        <DataMeasurements kind="changes" />
        <DataMeasurements kind="sheets" />
        <DataMeasurements kind="addresses" />
      </DeveloperDetails>
    </>
  );
}
function Revision({ demo }: { demo: ReturnType<typeof formatDemo> }) {
  const view = demo.presenter;
  const state = useSyncExternalStore(view.subscribe, view.getSnapshot);
  return <span>Revision {state.revision}</span>;
}
function Example({ demo }: { demo: ReturnType<typeof formatDemo> }) {
  const p = demo.presenter,
    state = useSyncExternalStore(p.subscribe, p.getSnapshot),
    info = demo.inspect();
  const [error, report] = useState("");
  const [copied, mark] = useState(false);
  const style = info.appearance ?? {};
  function update(patch: CellAppearance) {
    attempt(() => demo.style(patch));
  }
  function attempt(action: () => void) {
    try {
      action();
      report("");
    } catch (e) {
      report(e instanceof Error ? e.message : "Format rejected");
    }
  }
  return (
    <section>
      <div className="work">
        <div className="agent-actions">
          <label>
            Number format{" "}
            <select
              disabled={state.mode !== "navigate"}
              value={
                state.range.rows * state.range.columns > 1 ? "" : info.code
              }
              onChange={(e) => attempt(() => demo.change(e.target.value))}
            >
              <option value="" disabled>
                Apply to range
              </option>
              {numberFormats.map((code) => (
                <option key={code}>{code}</option>
              ))}
            </select>
          </label>
          <button
            disabled={state.mode !== "navigate"}
            onClick={() => attempt(() => demo.change("General"))}
          >
            Clear format
          </button>
        </div>
        <details className="style-options">
          <summary>Cell styles and layout</summary>
          <fieldset
            className="agent-actions"
            disabled={state.mode !== "navigate"}
          >
            <legend>Cell style</legend>
            <button
              aria-pressed={!!style.bold}
              onClick={() => update({ bold: !style.bold })}
            >
              Bold
            </button>
            <button
              aria-pressed={!!style.wrap}
              onClick={() => update({ wrap: !style.wrap })}
            >
              Wrap
            </button>
            <label>
              Alignment{" "}
              <select
                value={
                  state.range.rows * state.range.columns > 1
                    ? ""
                    : (style.align ?? "left")
                }
                onChange={(e) =>
                  update({ align: e.target.value as CellAppearance["align"] })
                }
              >
                <option value="" disabled>
                  Apply to range
                </option>
                {["left", "center", "right"].map((x) => (
                  <option key={x}>{x}</option>
                ))}
              </select>
            </label>
            {(["color", "fill", "border"] as const).map((k, i) => (
              <label key={k}>
                {["Text", "Fill", "Border"][i]}{" "}
                <input
                  type="color"
                  value={style[k] ?? ["#232b35", "#ffffff", "#e2e6eb"][i]}
                  onChange={(e) => update({ [k]: e.target.value })}
                />
              </label>
            ))}
            <button
              onClick={() => {
                demo.copyStyle();
                mark(true);
              }}
            >
              Copy style
            </button>
            <button disabled={!copied} onClick={() => attempt(demo.pasteStyle)}>
              Paste style
            </button>
            <button onClick={() => attempt(() => demo.style(null))}>
              Clear style
            </button>
          </fieldset>
          <fieldset
            className="agent-actions"
            disabled={state.mode !== "navigate"}
          >
            <legend>Sheet layout</legend>
            <button
              onClick={() =>
                attempt(() => demo.layout(info.merged ? "unmerge" : "merge"))
              }
            >
              {info.merged ? "Unmerge" : "Merge cells"}
            </button>
            <label>
              Stored width{" "}
              <select
                value={info.width ?? ""}
                onChange={(e) => {
                  const width = e.target.value;
                  attempt(() => demo.layout(width ? Number(width) : null));
                }}
              >
                <option value="">Default</option>
                {[96, 160, 220, 320].map((px) => (
                  <option key={px} value={px}>
                    {px} px
                  </option>
                ))}
              </select>
            </label>
          </fieldset>
        </details>
        <WorksheetGrid presenter={p} rows={8} columns={4} />
        <FormattedCopy
          key={state.revision}
          book={state.book}
          disabled={state.mode !== "navigate"}
        />
      </div>
      <aside className="ranges">
        <h2>Selected range · {p.project(1, 1).label}</h2>
        <p>
          Raw <code>{info.raw}</code>
        </p>
        <p>
          Display <code>{info.display || "blank"}</code>
        </p>
        <p>
          Drag across cells to format a range. Double-click a number to edit it.
        </p>
        <details className="style-options">
          <summary>Test an unsupported format</summary>
          <button
            disabled={state.mode !== "navigate"}
            onClick={() => attempt(() => demo.change("[Blue]0"))}
          >
            Try unsupported code
          </button>
        </details>
        <fieldset
          className="agent-actions"
          disabled={state.mode !== "navigate"}
        >
          <legend>Conditional rules · A2:B4</legend>
          {!state.book.conditions?.length ? (
            <button onClick={() => attempt(() => demo.rules("enable"))}>
              Enable rules
            </button>
          ) : (
            <>
              <ol>
                {state.book.conditions.map((r, i) => (
                  <li key={r.expression}>
                    <code>{r.expression}</code>
                    {info.condition.matches.includes(i)
                      ? " · matched"
                      : info.condition.errors.includes(i)
                        ? " · unavailable"
                        : ""}
                    {r.stop ? " · stop" : ""}
                  </li>
                ))}
              </ol>
              <button onClick={() => attempt(() => demo.rules("reverse"))}>
                Reverse priority
              </button>
              <button
                aria-pressed={!!state.book.conditions[0].stop}
                onClick={() => attempt(() => demo.rules("stop"))}
              >
                Stop after first match
              </button>
              <button onClick={() => attempt(() => demo.rules("threshold"))}>
                Set B4 to 2000
              </button>
              <button onClick={() => attempt(() => demo.rules("clear"))}>
                Clear rules
              </button>
              <p>Clear rules before exporting XLSX.</p>
            </>
          )}
        </fieldset>
        <p role="status">{error}</p>{" "}
        {state.book.dateSystem === 1900 && (
          <p>
            Serial 60 displays as 1900-02-29 here. LibreOffice Calc 26.2.7.3
            shows 1900-02-28 for the same stored number.
          </p>
        )}
      </aside>
    </section>
  );
}
const frame = () =>
  new Promise<void>((resolve) => requestAnimationFrame(() => resolve()));
function Measure() {
  const host = useRef<HTMLDivElement>(null),
    run = useRef(0);
  const [rows, size] = useState(50000),
    [unique, setUnique] = useState(1),
    [running, busy] = useState(false),
    [message, report] = useState(""),
    [done, finish] = useState(0);
  useLayoutEffect(
    () => () => {
      run.current++;
    },
    [],
  );
  async function measure() {
    const id = ++run.current;
    busy(true);
    finish(0);
    report("Preparing sheet…");
    let release: (() => void) | undefined, dispose: (() => void) | undefined;
    try {
      await frame();
      if (id !== run.current) return;
      const m = formatWorkload(rows, unique);
      dispose = m.dispose;
      const start = performance.now();
      m.apply();
      const applied = performance.now();
      release = mountWorksheet(host.current!, {
        presenter: m.presenter,
        rows: 10,
        columns: 4,
      });
      const mounted = performance.now();
      await frame();
      const steps: number[] = [],
        times: number[] = [];
      for (let i = 1; i <= 26; i++) {
        if (id !== run.current) return;
        const now = performance.now();
        m.jump(i <= 13 ? 9 + i : Math.floor(((rows - 1) * (i - 13)) / 13));
        await frame();
        (i <= 13 ? steps : times).push(performance.now() - now);
      }
      if (id !== run.current) return;
      const cells = host.current!.querySelectorAll("td");
      if (
        cells.length !== 40 ||
        !host.current!.textContent?.includes("12.5%") ||
        m.presenter.project(10, 4).origin.row !== rows - 10
      )
        throw Error("Window check failed");
      const stats = m.stats();
      report(
        rows +
          " rows · " +
          stats.unique +
          (stats.unique === 1 ? " visual style · " : " visual styles · ") +
          stats.bytes +
          " metadata bytes (JSON) · 26 window updates · " +
          (applied - start).toFixed(2) +
          " ms apply · " +
          (mounted - applied).toFixed(2) +
          " ms mount · " +
          steps.sort((a, b) => a - b)[6].toFixed(2) +
          " ms median row step · " +
          times.sort((a, b) => a - b)[6].toFixed(2) +
          " ms median jump to frame · 40 cells",
      );
      finish(rows);
    } catch (e) {
      if (id === run.current)
        report(e instanceof Error ? e.message : "Measurement failed");
    } finally {
      release?.();
      dispose?.();
      if (id === run.current) busy(false);
    }
  }
  return (
    <div className="presence">
      <div className="agent-actions">
        <label>
          Format rows{" "}
          <select
            disabled={running}
            value={rows}
            onChange={(e) => size(Number(e.target.value))}
          >
            <option>50000</option>
            <option>100000</option>
          </select>
        </label>
        <label>
          Style count{" "}
          <select
            disabled={running}
            value={unique}
            onChange={(e) => setUnique(Number(e.target.value))}
          >
            <option>1</option>
            <option>32</option>
          </select>
        </label>
        <button disabled={running} onClick={measure}>
          Measure formatting
        </button>
        <button
          disabled={!running}
          onClick={() => {
            run.current++;
            busy(false);
            report("Cancelled");
          }}
        >
          Stop measurement
        </button>
      </div>
      <p role="status" data-formatted={done}>
        {message}
      </p>
      <div ref={host} />
    </div>
  );
}

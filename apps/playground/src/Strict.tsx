import { rateColumn, showRates } from "./rate";
import { FormatPanel } from "./FormatPanel";
import { DirtyPanel } from "./DirtyPanel";
import { CopyPanel } from "./CopyPanel";
import { Conversion, Rename } from "./Conversion";
import { useRef, useLayoutEffect, useState, useSyncExternalStore } from "react";
import {
  createSchemaSession,
  createRecordPresenter,
  type RecordPresenter,
  type RecordSession,
  formatField,
  validateRecords,
  type StrictSnapshot,
} from "@dattum/core";
import { mountRecords } from "@dattum/dom";
import { RecordGrid, DataGrid } from "@dattum/react";

const config = {
  strict: true,
  columns: [
    { field: "sku", title: "SKU", type: "text" },
    { field: "stock", title: "Stock", type: "number", integer: true, min: 0 },
    { field: "active", title: "Active", type: "boolean" },
    { field: "date", title: "Arrival", type: "date", nullable: true },
    {
      field: "status",
      title: "Status",
      type: "singleSelect",
      options: [
        { id: "ready", label: "Ready" },
        { id: "held", label: "On hold" },
      ],
    },
    rateColumn,
  ],
  rows: [
    {
      id: "p1",
      rate: 0.125,
      sku: "0012",
      stock: 10,
      active: false,
      date: null,
      status: "held",
    },
    {
      id: "p2",
      rate: 0.05,
      sku: "0002",
      stock: 2,
      active: true,
      date: "2026-05-01",
      status: "ready",
    },
    {
      id: "p3",
      sku: "0108",
      stock: 8,
      active: true,
      date: "2026-04-15",
      status: "ready",
      rate: 1,
    },
    {
      id: "p4",
      sku: "0017",
      stock: 0,
      active: false,
      date: null,
      status: "held",
      rate: null,
    },
  ],
} as const;
function Records({ state }: { state: StrictSnapshot }) {
  return (
    <div className="typed-records" data-testid="typed-records">
      <table>
        <thead>
          <tr>
            {state.columns.map((c) => (
              <th key={c.field}>
                {c.title}
                <small>
                  {c.type}
                  {c.nullable ? " · nullable" : ""}
                </small>
              </th>
            ))}
          </tr>
        </thead>
        <tbody>
          {state.rows.map((row) => (
            <tr key={row.id}>
              {state.columns.map((c) => {
                const v = row[c.field];
                return (
                  <td key={c.field}>
                    {formatField(c, v) || "—"}
                    <small>
                      {JSON.stringify(v)} · {v === null ? "null" : typeof v}
                    </small>
                  </td>
                );
              })}
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}
function PlainRecords({ p }: { p: RecordPresenter }) {
  const ref = useRef<HTMLDivElement>(null);
  useLayoutEffect(() => mountRecords(ref.current!, p), [p]);
  return <div ref={ref} />;
}
function Paste({ p, text }: { p: RecordPresenter; text: string }) {
  const { draft } = useSyncExternalStore(p.subscribe, p.getSnapshot);
  return (
    <button disabled={draft !== undefined} onClick={() => p.paste(text)}>
      Paste records
    </button>
  );
}
function Editors({ grid }: { grid: RecordSession }) {
  const [presenter, set] = useState<RecordPresenter>();
  const [rateMode, setRateMode] = useState("percent");
  const [host, select] = useState("react");
  const [text, change] = useState("8\tTRUE\n9\tbad");
  useLayoutEffect(() => {
    const p = createRecordPresenter(grid);
    p.select({ id: grid.getState().rows[0].id, field: "stock" });
    set(p);
    return () => p.dispose();
  }, [grid]);
  useLayoutEffect(() => {
    if (presenter && rateMode === "percent") return showRates(presenter);
  }, [presenter, rateMode]);
  if (!presenter) return null;
  return (
    <>
      <div className="controls">
        <label>
          Record host{" "}
          <select value={host} onChange={(e) => select(e.target.value)}>
            <option value="react">React</option>
            <option value="js">Plain JS</option>
          </select>
        </label>
        <label>
          Rate display{" "}
          <select
            value={rateMode}
            onChange={(event) => setRateMode(event.target.value)}
          >
            <option value="percent">Percentage (0.0%)</option>
            <option value="general">General</option>
          </select>
        </label>
        <label>
          Record paste{" "}
          <textarea
            rows={2}
            value={text}
            onChange={(e) => change(e.target.value)}
          />
        </label>
        <Paste p={presenter} text={text} />
      </div>
      {host === "react" ? (
        <RecordGrid presenter={presenter} />
      ) : (
        <PlainRecords p={presenter} />
      )}
      <FormatPanel view={presenter} />
      <CopyPanel view={presenter} />
    </>
  );
}
export function Strict() {
  const host = useRef<HTMLDivElement>(null);
  const [grid] = useState(() => createSchemaSession(config));
  const state = useSyncExternalStore(grid.subscribe, grid.getState);
  const [typed, choose] = useState(true);
  const [error, setError] = useState("");
  const flexible = {
    columns: config.columns.map(({ field, title }) => ({ field, title })),
    rows: config.rows.map((r) => ({
      id: r.id,
      ...Object.fromEntries(
        config.columns.map((c) => [c.field, formatField(c, r[c.field])]),
      ),
    })),
  };
  function check() {
    const result = validateRecords(config.columns, [
      { ...config.rows[0], stock: "12" },
    ]);
    if (!result.ok) {
      const { id, field, expected, code } = result.error;
      setError([id, field, "expected " + expected, code].join(" · "));
    }
  }
  return (
    <div className="presentation" ref={host}>
      <div className="controls">
        <h1>Record types</h1>
        <button aria-pressed={typed} onClick={() => choose(true)}>
          Typed
        </button>
        <button aria-pressed={!typed} onClick={() => choose(false)}>
          Flexible
        </button>
      </div>
      <div hidden={!typed}>
        <DirtyPanel editor={grid} host={host} />
      </div>
      {typed ? (
        <>
          <p>
            Compare the display value with the stored value and its type below.
            The invalid sample sends stock as a string.
          </p>
          <div className="controls">
            <button
              onClick={() =>
                grid.sort("stock", state.sort?.descending === false)
              }
            >
              Sort stock
            </button>
            <button onClick={check}>Check invalid row</button>
            <span role="status">{error}</span>
          </div>
          <p>
            Select a rate to edit its fraction from 0 to 1. Try 0.125 for 12.5%.
            For the sample paste, start at Stock on the first row and correct
            “bad” to “FALSE”.
          </p>
          <Editors grid={grid} />
          <h2>Stored values · revision {state.revision}</h2>
          <Records state={state} />
          <Rename grid={grid} />
          <Conversion />
        </>
      ) : (
        <>
          <p>
            This separate sample stores each field as text. Remount to reset it.
          </p>
          <DataGrid initialConfig={flexible} />
        </>
      )}
    </div>
  );
}

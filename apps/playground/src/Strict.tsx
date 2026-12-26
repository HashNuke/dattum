import { useState, useSyncExternalStore } from "react";
import {
  createDataGrid,
  formatField,
  validateRecords,
  type StrictSnapshot,
} from "@dattam/core";
import { DataGrid } from "@dattam/react";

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
  ],
  rows: [
    {
      id: "p1",
      sku: "0012",
      stock: 10,
      active: false,
      date: null,
      status: "held",
    },
    {
      id: "p2",
      sku: "0002",
      stock: 2,
      active: true,
      date: "2026-05-01",
      status: "ready",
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
export function Strict() {
  const [grid] = useState(() => createDataGrid(config));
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
    <div className="presentation">
      <div className="controls">
        <h1>Record types</h1>
        <button aria-pressed={typed} onClick={() => choose(true)}>
          Typed
        </button>
        <button aria-pressed={!typed} onClick={() => choose(false)}>
          Flexible
        </button>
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
          <Records state={state} />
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

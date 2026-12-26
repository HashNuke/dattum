import { SalesDownload } from "./SalesDownload";
import { useLayoutEffect, useState, useSyncExternalStore } from "react";
import { money, salesTable, type SalesTable } from "./sales-table";
export function Pivots() {
  const [generation, reset] = useState(0);
  return <Session key={generation} reset={() => reset((n) => n + 1)} />;
}
function Session({ reset }: { reset: () => void }) {
  const [model, set] = useState<SalesTable>();
  useLayoutEffect(() => {
    const m = salesTable();
    set(m);
    return m.dispose;
  }, []);
  return model ? <Source model={model} reset={reset} /> : null;
}
function Source({ model, reset }: { model: SalesTable; reset: () => void }) {
  const state = useSyncExternalStore(model.subscribe, model.getSnapshot),
    [error, report] = useState("");
  function attempt(fn: () => void) {
    try {
      fn();
      report("");
    } catch (e) {
      report(e instanceof Error ? e.message : "Update rejected");
    }
  }
  return (
    <div className="presence">
      <div className="bar">
        <h1>SalesData · {state.area}</h1>
        <button onClick={reset}>Reset Sales</button>
      </div>
      <div className="agent-actions">
        <SalesDownload key={state.revision} book={model.editor.getWorkbook()} />
        <button onClick={model.sort}>Sort units</button>
        <label>
          Source filter{" "}
          <select
            value={state.filter}
            onChange={(e) => model.filter(e.target.value)}
          >
            <option value="">All products</option>
            <option>Tea</option>
            <option>Coffee</option>
          </select>
        </label>
        <button onClick={() => attempt(model.append)}>Append West Tea</button>
        <button disabled={!state.undo} onClick={() => attempt(model.undo)}>
          Undo source
        </button>
        <button disabled={!state.redo} onClick={() => attempt(model.redo)}>
          Redo source
        </button>
        <button onClick={() => attempt(() => salesTable(true).dispose())}>
          Try duplicate headers
        </button>
      </div>
      <p role="status">{error}</p>
      <div className="dattam-viewport">
        <table
          className="dattam"
          style={{ minWidth: 870 }}
          aria-label="Sales source"
        >
          <thead>
            <tr>
              <th scope="col">Row</th>
              {state.table.fields.map((name) => (
                <th
                  key={name}
                  scope="col"
                  aria-sort={
                    name === "Units" && state.descending !== undefined
                      ? state.descending
                        ? "descending"
                        : "ascending"
                      : undefined
                  }
                  style={name === "Units" ? { width: 205 } : undefined}
                >
                  {name}
                </th>
              ))}
              <th scope="col">Formula</th>
            </tr>
          </thead>
          <tbody>
            {state.rows.map(({ id, row, values, formula }) => {
              const address = "C" + (row + 1);
              return (
                <tr key={id}>
                  <th scope="row">{row + 1}</th>
                  <td>{values[0]}</td>
                  <td>{values[1]}</td>
                  <td>
                    <form
                      key={String(values[2])}
                      onSubmit={(e) => {
                        e.preventDefault();
                        const n = Number(
                          new FormData(e.currentTarget).get("units"),
                        );
                        attempt(() => model.edit(id, n));
                      }}
                    >
                      <input
                        aria-label={"Units in " + address}
                        style={{ width: 68 }}
                        type="number"
                        min={0}
                        max={9999}
                        required
                        name="units"
                        defaultValue={String(values[2])}
                      />{" "}
                      <button>Save {address}</button>
                    </form>
                  </td>
                  <td>{money(Number(values[3]))}</td>
                  <td>{money(Number(values[4]))}</td>
                  <td>
                    <code>{formula}</code>
                  </td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
      <div className="agent-actions">
        <strong>Table {money(state.total)}</strong>
        <span>Fixed {money(state.fixed)}</span>
        <span>Revision {state.revision}</span>
      </div>
      <p>
        Source filters only change this view. The table total includes appended
        rows. The fixed total always uses E2:E5.
      </p>
    </div>
  );
}

import { DeveloperDetails } from "./DeveloperDetails";
import example from "../../../packages/xlsx/fixtures/calc-pivot.xlsx?url&inline";
import { readStoredCell } from "@dattam/core";
import { PivotBenchmark } from "./bench/PivotBenchmark";
import { PivotReport } from "./PivotReport";
import { SalesFilters } from "./SalesFilters";
import "./pivots.css";
import { SalesDownload } from "./SalesDownload";
import { useRef, useLayoutEffect, useState, useSyncExternalStore } from "react";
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
  }, []);
  const [message, notify] = useState(""),
    [loading, load] = useState(false);
  const [sequence, bump] = useState(0);
  const task = useRef<AbortController | null>(null);
  useLayoutEffect(
    () => () => {
      task.current?.abort();
    },
    [],
  );
  useLayoutEffect(() => () => model?.dispose(), [model]);
  async function openExample() {
    load(true);
    notify("");
    const controller = new AbortController();
    task.current = controller;
    try {
      const { importXlsx } = await import("@dattam/xlsx");
      const { signal } = controller;
      const { pivot, workbook } = await importXlsx(
        await (await fetch(example, { signal })).arrayBuffer(),
        { signal },
      );
      if (!pivot || pivot.range !== "A1:E5") throw Error("Unsupported example");
      const sheet = workbook.sheets.find((s) => s.id === pivot.sourceSheetId)!;
      // Make an editable copy of this known example. Recreate Amount as a
      // product so editing Units can recalculate the originally literal totals.
      const inputs = Array.from({ length: 4 }, (_, i) =>
        Array.from(
          { length: 4 },
          (_, column) =>
            readStoredCell(sheet, { row: i + 1, column }) as string | number,
        ),
      );
      const next = salesTable(false, inputs);
      next.refreshPivot(pivot.definition);
      set(next);
      bump((n) => n + 1);
      notify("Editable copy of the Calc example · Sales A1:E5");
    } catch {
      if (!controller.signal.aborted)
        notify("Could not open the Calc example.");
    } finally {
      load(false);
    }
  }
  return model ? (
    <>
      <Source key={sequence} model={model} reset={reset} />
      <div className="agent-actions">
        <button disabled={loading} onClick={openExample}>
          Open Calc example
        </button>
        <span>
          Replaces this demo and calculates Amount from Units and Unit price.
        </span>
        <span role="status">{message}</span>
      </div>
    </>
  ) : null;
}
function Source({ model, reset }: { model: SalesTable; reset: () => void }) {
  const state = useSyncExternalStore(model.subscribe, model.getSnapshot),
    [error, report] = useState("");
  const [field, choose] = useState(""),
    opener = useRef<HTMLButtonElement>(null);
  function close() {
    choose("");
    opener.current?.focus();
  }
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
        <button onClick={model.sort}>Sort units</button>
        <button
          onClick={(e) => {
            opener.current = e.currentTarget;
            choose(field || "Region");
          }}
        >
          Filters ({state.filters.length})
        </button>
        {state.filters.length > 0 && (
          <button onClick={() => model.setFilters([])}>Clear filters</button>
        )}
        <span role="status">
          {state.rows.length} of {state.table.rows - 1} rows
        </span>
        <button onClick={() => attempt(model.append)}>Append West Tea</button>
        <button disabled={!state.undo} onClick={() => attempt(model.undo)}>
          Undo source
        </button>
        <button disabled={!state.redo} onClick={() => attempt(model.redo)}>
          Redo source
        </button>
      </div>
      <p role="status">{error}</p>
      <div className="sales-area">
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
                    {name}{" "}
                    <button
                      className="filter-field"
                      aria-label={"Filter " + name}
                      aria-expanded={field === name}
                      aria-pressed={state.filters.some((c) => c.field === name)}
                      onClick={(e) => {
                        opener.current = e.currentTarget;
                        choose(name);
                      }}
                    >
                      <svg
                        width="15"
                        height="15"
                        viewBox="0 0 16 16"
                        aria-hidden="true"
                      >
                        <path
                          d="M1 3h14M4 8h8M6 13h4"
                          stroke="currentColor"
                          strokeWidth="1.7"
                        />
                      </svg>
                    </button>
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
          {!state.rows.length && (
            <p>No matching rows. Clear filters to see all sales.</p>
          )}
        </div>
        {field && (
          <SalesFilters
            key={field}
            field={field}
            choose={choose}
            close={close}
            model={model}
          />
        )}
      </div>
      <div className="agent-actions">
        <strong>Table {money(state.total)}</strong>
        <span>Fixed {money(state.fixed)}</span>
      </div>
      <p>
        Source filters only change this view. The table total includes appended
        rows. The fixed total always uses E2:E5.
      </p>
      <PivotReport model={model} />
      <div className="agent-actions">
        {" "}
        <SalesDownload
          key={JSON.stringify([state.revision, state.pivot.definition])}
          book={model.editor.getWorkbook()}
          pivot={state.pivot}
        />
      </div>
      <DeveloperDetails>
        <div className="agent-actions">
          <span>Revision {state.revision}</span>
          <button onClick={() => attempt(() => salesTable(true).dispose())}>
            Try duplicate headers
          </button>
        </div>
        <PivotBenchmark />
      </DeveloperDetails>
    </div>
  );
}

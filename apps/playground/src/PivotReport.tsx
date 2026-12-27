import { useState } from "react";
import type { PivotCell, PivotDefinition } from "@dattum/core";
import { money, type SalesTable } from "./sales-table";
const slots = ["row", "column", "value"] as const;
const labels = { row: "Rows", column: "Columns", value: "Values" };
export function PivotReport({ model }: { model: SalesTable }) {
  const { pivot, stale, table } = model.getSnapshot(),
    spec = pivot.definition;
  const [error, report] = useState(""),
    [detail, show] = useState("");
  function refresh(next = spec) {
    try {
      model.refreshPivot(next);
      show("");
      report("");
    } catch (e) {
      report(e instanceof Error ? e.message : "Cannot update pivot");
    }
  }
  function assign(axis: (typeof slots)[number], field: string) {
    if (!table.fields.includes(field)) return;
    const swap = slots.find((key) => spec[key] === field);
    refresh({
      ...spec,
      ...(swap ? { [swap]: spec[axis] } : {}),
      [axis]: field,
    });
  }
  function result(cell: PivotCell, grand = false) {
    const text =
      spec.aggregate === "sum" && spec.value !== "Units"
        ? money(cell.value)
        : String(cell.value);
    return (
      <button
        disabled={stale || !cell.ids.length}
        onClick={() =>
          show(
            "Source rows " +
              model
                .drill(cell)
                .map((r) => r.row + 1)
                .join(", "),
          )
        }
      >
        {grand ? "Grand total " : ""}
        {text}
      </button>
    );
  }
  return (
    <div className="pivot-view">
      <div className="bar">
        <h2>Sales summary</h2>
        <button onClick={() => refresh()}>Refresh pivot</button>
      </div>
      {stale && (
        <p role="status">Source changed. Refresh to update the report.</p>
      )}
      <div className="pivot-builder">
        <div className="pivot-results">
          <table aria-label="Sales summary">
            <thead>
              <tr>
                <th>
                  {spec.row} / {spec.column}
                </th>
                {pivot.columns.map((c) => (
                  <th key={String(c)}>{String(c)}</th>
                ))}
                <th>Total</th>
              </tr>
            </thead>
            <tbody>
              {pivot.rows.map((r) => (
                <tr key={String(r.key)}>
                  <th scope="row">{String(r.key)}</th>
                  {r.cells.map((c, i) => (
                    <td key={i}>{result(c)}</td>
                  ))}
                  <td>{result(r.total)}</td>
                </tr>
              ))}
            </tbody>
            <tfoot>
              <tr>
                <th>Total</th>
                {pivot.totals.map((c, i) => (
                  <td key={i}>{result(c)}</td>
                ))}
                <td>{result(pivot.total, true)}</td>
              </tr>
            </tfoot>
          </table>
          <p role="status">
            {!stale && detail
              ? detail
              : "Choose a total to find the sales behind it."}
          </p>
          <p>The Sales download contains the source table only.</p>
        </div>
        <div className="pivot-options">
          <p>Drag fields or choose them below.</p>
          <div className="fields">
            {table.fields.map((f) => (
              <span
                key={f}
                draggable
                data-field={f}
                onDragStart={(e) => e.dataTransfer.setData("text/plain", f)}
              >
                {f}
              </span>
            ))}
          </div>
          {slots.map((axis) => (
            <label
              key={axis}
              data-axis={axis}
              onDragOver={(e) => e.preventDefault()}
              onDrop={(e) => {
                e.preventDefault();
                assign(axis, e.dataTransfer.getData("text/plain"));
              }}
            >
              {labels[axis]}
              <select
                value={spec[axis]}
                onChange={(e) => assign(axis, e.target.value)}
              >
                {table.fields.map((f) => (
                  <option key={f}>{f}</option>
                ))}
              </select>
            </label>
          ))}
          <label>
            Summarize by
            <select
              value={spec.aggregate}
              onChange={(e) =>
                refresh({
                  ...spec,
                  aggregate: e.target.value as PivotDefinition["aggregate"],
                })
              }
            >
              <option value="sum">Sum</option>
              <option value="count">Count</option>
            </select>
          </label>
          <label>
            Report filter
            <select
              value={String(spec.filter?.equals ?? "")}
              onChange={(e) =>
                refresh({
                  ...spec,
                  filter: e.target.value
                    ? { field: "Product", equals: e.target.value }
                    : undefined,
                })
              }
            >
              <option value="">All products</option>
              <option>Tea</option>
              <option>Coffee</option>
            </select>
          </label>
          {error && <p role="alert">{error}</p>}
        </div>
      </div>
    </div>
  );
}

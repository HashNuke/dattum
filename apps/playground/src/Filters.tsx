import { DataMeasurements } from "./DataMeasurements";
import { DeveloperDetails } from "./DeveloperDetails";
import { useLayoutEffect, useState } from "react";
import { FilterGrid } from "@dattum/react";
import {
  createDataGrid,
  createSpreadsheet,
  createWorkbook,
  readStoredCell,
  SET_FIELD_COMMAND,
  createFilterView,
  type FilterSource,
  type FilterView,
} from "@dattum/core";
const items = ["Tea", "Coffee", "Green tea", "Cocoa"].map((Item, i) => ({
  id: String(i + 2),
  Item,
  Stock: [8, 3, 5, 0][i],
  Location: i % 2 ? "London" : "Leeds",
}));
const fields = [
  { field: "Item", type: "text" },
  { field: "Stock", type: "number" },
  { field: "Location", type: "text" },
] as const;
const columns = fields.map((f) => ({ ...f, title: f.field }));
function source(mode: string): FilterSource {
  if (mode === "Strict records") {
    const grid = createDataGrid({ strict: true, columns, rows: items });
    return {
      fields,
      subscribe: grid.subscribe,
      read: () =>
        grid.getState().rows.map((r) => ({
          id: r.id,
          values: fields.map((f) => r[f.field]),
        })),
      write(id, field, value) {
        const result = grid.apply(grid.getChangeRevision(), [
          { id, field, value },
        ]);
        if (!result.ok) throw Error(result.error.expected);
      },
    };
  }
  if (mode === "Text records") {
    const grid = createDataGrid({
      columns,
      rows: items.map((r) => ({ ...r, Stock: String(r.Stock) })),
    });
    return {
      fields: fields.map((f) => ({ ...f, type: "text" })),
      subscribe: grid.subscribe,
      read: () => {
        const { data } = grid.getState();
        if (data.kind !== "table") throw Error("Expected records");
        return data.rows.map((r) => ({
          id: r.id,
          values: fields.map((f) => r[f.field]),
        }));
      },
      write(id, field, value) {
        if (
          !grid.dispatchCommand(SET_FIELD_COMMAND, {
            id,
            field,
            value: String(value),
          })
        )
          throw Error("Edit rejected");
      },
    };
  }
  const sheetId = "inventory";
  const cells = [
    fields.map((f) => f.field),
    ...items.map((r) => fields.map((f) => r[f.field])),
  ].flatMap((values, row) =>
    values.map((value, column) => ({ row, column, value })),
  );
  const editor = createSpreadsheet({
    workbook: createWorkbook([{ id: sheetId, name: "Inventory", cells }]),
  });
  return {
    fields,
    subscribe: editor.subscribe,
    read: () =>
      items.map(({ id }) => ({
        id,
        values: fields.map((_, column) => {
          const value = readStoredCell(editor.getWorkbook().sheets[0], {
            row: Number(id) - 1,
            column,
          });
          if (typeof value === "object") throw Error("Expected literal values");
          return value;
        }),
      })),
    write(id, field, value) {
      editor.apply(editor.getChangeRevision(), [
        {
          sheetId,
          row: Number(id) - 1,
          column: fields.findIndex((f) => f.field === field),
          value,
        },
      ]);
    },
  };
}
function measure(n: number) {
  const rows = Array.from({ length: n }, (_, i) => ({
    id: String(i),
    values: [i % 2 ? "Coffee" : "Tea", i % 4, "Leeds"],
  }));
  let notify = () => {};
  const view = createFilterView({
    fields,
    read: () => rows,
    subscribe(fn) {
      notify = fn;
      return () => {};
    },
  });
  try {
    const start = performance.now();
    view.filter({ op: "contains", field: "Item", value: "Tea" });
    view.filter({ op: "gt", field: "Stock", value: 0 });
    const end = performance.now(),
      matches = view.getSnapshot().rows.length;
    rows[0] = { id: "0", values: ["Tea", 2, "Leeds"] };
    notify();
    const elapsed = performance.now() - end;
    if (matches !== n / 4 || view.getSnapshot().rows.length !== matches + 1)
      throw Error("Count mismatch");
    return (
      matches +
      " matches · " +
      (end - start).toFixed(1) +
      " ms for two filters · " +
      elapsed.toFixed(1) +
      " ms to reapply after one edit" +
      (n === 50000 && end - start > 50 ? " · Review timing above 50 ms" : "")
    );
  } finally {
    view.dispose();
  }
}
export function Filters() {
  const [mode, choose] = useState("Worksheet"),
    [result, report] = useState(""),
    [instance, reset] = useState(0);
  return (
    <div className="presence">
      <div className="bar">
        <h1>Inventory</h1>
        <button onClick={() => reset((n) => n + 1)}>Reset</button>
      </div>
      <p>
        Filter Item by names containing tea. Select Stock to sort the matching
        rows.
      </p>
      <Region key={mode + instance} mode={mode} />
      <DeveloperDetails>
        <div className="agent-actions">
          {" "}
          <label>
            Source type{" "}
            <select value={mode} onChange={(e) => choose(e.target.value)}>
              {["Worksheet", "Strict records", "Text records"].map((t) => (
                <option key={t}>{t}</option>
              ))}
            </select>
          </label>
          <span>Changing source starts a fresh sample.</span>
        </div>
        <h2>Measure filter performance</h2>
        <div className="agent-actions">
          {[50000, 100000].map((n) => (
            <button key={n} onClick={() => report(measure(n))}>
              Measure {n} rows
            </button>
          ))}
          <output>{result}</output>
        </div>
        <DataMeasurements kind="list" />
      </DeveloperDetails>
    </div>
  );
}
function Region({ mode }: { mode: string }) {
  const [view, set] = useState<FilterView>();
  useLayoutEffect(() => {
    const v = createFilterView(source(mode));
    set(v);
    return v.dispose;
  }, [mode]);
  return view ? <FilterGrid view={view} /> : null;
}

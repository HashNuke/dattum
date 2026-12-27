import { useLayoutEffect, useRef, useState } from "react";
import type { ColumnFilter } from "@dattum/core";
import type { SalesTable } from "./sales-table";
export function SalesFilters({
  model,
  field,
  choose,
  close,
}: {
  model: SalesTable;
  field: string;
  choose: (name: string) => void;
  close: () => void;
}) {
  const { filters, table } = model.getSnapshot(),
    existing = filters.find((c) => c.field === field);
  const [op, setOp] = useState<ColumnFilter["op"]>(existing?.op ?? "equals"),
    [value, set] = useState(
      existing && existing.op !== "blank" ? String(existing.value) : "",
    ),
    [error, report] = useState("");
  const numeric = table.fields.indexOf(field) >= 2;
  const first = useRef<HTMLSelectElement>(null);
  useLayoutEffect(() => first.current?.focus(), []);
  const without = (name: string) => filters.filter((f) => f.field !== name);
  function apply() {
    const n = Number(value);
    if (op !== "blank" && !value.trim()) return report("Enter a value");
    if (op !== "blank" && numeric && !Number.isFinite(n))
      return report("Enter a number");
    const condition: ColumnFilter =
      op === "blank"
        ? { op, field }
        : op === "equals"
          ? { op, field, value: numeric ? n : value }
          : op === "contains"
            ? { op, field, value }
            : { op, field, value: n };
    model.setFilters([...without(field), condition]);
    report("");
  }
  return (
    <aside
      className="sales-filters"
      aria-label="Source filters"
      onKeyDown={(e) => {
        if (e.key === "Escape") close();
      }}
    >
      <div className="bar">
        <h2>Filters</h2>
        <button onClick={close}>Close</button>
      </div>
      {filters.map((c) => (
        <div key={c.field} className="filter-rule">
          <button onClick={() => choose(c.field)}>
            {c.field}{" "}
            {
              {
                blank: "is blank",
                equals: "=",
                lt: "<",
                gt: ">",
                contains: "contains",
              }[c.op]
            }{" "}
            {c.op !== "blank" && String(c.value)}
          </button>
          <button
            aria-label={"Remove " + c.field}
            onClick={() => {
              model.setFilters(without(c.field));
              first.current?.focus();
            }}
          >
            ×
          </button>
        </div>
      ))}
      <form
        onSubmit={(e) => {
          e.preventDefault();
          apply();
        }}
      >
        <label>
          Filter field
          <select
            ref={first}
            value={field}
            onChange={(e) => choose(e.target.value)}
          >
            {table.fields.map((f) => (
              <option key={f}>{f}</option>
            ))}
          </select>
        </label>
        <label>
          Condition
          <select
            value={op}
            onChange={(e) => setOp(e.target.value as typeof op)}
          >
            <option value="equals">Equals</option>
            {numeric ? (
              <>
                <option value="gt">Greater than</option>
                <option value="lt">Less than</option>
              </>
            ) : (
              <option value="contains">Contains</option>
            )}
            <option value="blank">Is blank</option>
          </select>
        </label>
        {op !== "blank" && (
          <label>
            Filter value
            <input value={value} onChange={(e) => set(e.target.value)} />
          </label>
        )}
        {error && <p role="alert">{error}</p>}
        <button>Apply filter</button>
      </form>
      <p>All conditions must match. These filters only hide source rows.</p>
    </aside>
  );
}

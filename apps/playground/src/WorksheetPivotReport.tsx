import { ChevronLeft, ChevronRight } from "lucide-react";
import { useState, useLayoutEffect, useRef } from "react";
import type {
  PivotCell,
  PivotDefinition,
  PivotDetails,
  PivotKey,
  SourceRecord,
  WorksheetPivot,
  WorksheetPivotReport,
} from "@dattum/core";
import { columnLabels } from "./column-labels";
import { choiceLabels } from "./pivot-settings";

type PagerProps = {
  total: number;
  offset: number;
  limit: number;
  label: string;
  turn: (offset: number) => void;
};

function Pages({ total, offset, limit, label, turn }: PagerProps) {
  const previous = useRef<HTMLButtonElement>(null),
    next = useRef<HTMLButtonElement>(null);
  const pressed = useRef<HTMLButtonElement>(null);
  useLayoutEffect(() => {
    const trigger = pressed.current;
    if (trigger?.disabled)
      (trigger === previous.current ? next : previous).current?.focus();
    pressed.current = null;
  }, [offset]);
  if (total <= limit) return null;
  return (
    <div className="pivot-pages">
      <small>
        {offset + 1}–{Math.min(total, offset + limit)} of {total} {label}
      </small>
      <button
        type="button"
        ref={previous}
        aria-label={"Previous " + label}
        disabled={!offset}
        onClick={(e) => {
          pressed.current = e.currentTarget;
          turn(offset - limit);
        }}
      >
        <ChevronLeft aria-hidden="true" size={16} />
      </button>
      <button
        type="button"
        ref={next}
        aria-label={"Next " + label}
        disabled={offset + limit >= total}
        onClick={(e) => {
          pressed.current = e.currentTarget;
          turn(offset + limit);
        }}
      >
        <ChevronRight aria-hidden="true" size={16} />
      </button>
    </div>
  );
}

export function PivotFields({
  pivot,
  initial,
  report,
  idle,
  apply,
  cancel,
}: {
  pivot: WorksheetPivot;
  initial: PivotDefinition;
  report?: WorksheetPivotReport;
  idle: boolean;
  apply: (settings: PivotDefinition) => void;
  cancel: () => void;
}) {
  const [draft, set] = useState(initial);
  const [where, filter] = useState(initial.filter?.field ?? "");
  const [offset, move] = useState(0);
  const [error, warn] = useState("");
  const [choices, show] = useState(() =>
    where ? pivot.choices(where) : undefined,
  );
  const labels = pivot.fields.map((f) => f.label);
  const label = columnLabels(labels, pivot.range);
  const options = labels.map((name) => (
    <option key={name} value={name}>
      {label(name)}
    </option>
  ));
  const values = choices?.values ?? [];
  const display = (key: PivotKey) => report?.label(where, key) ?? String(key);
  const text = choiceLabels(values, display, offset);
  const selected = draft.filter ? values.indexOf(draft.filter.equals) : -1;
  function choose(field: string, start = 0) {
    try {
      const next = field ? pivot.choices(field, start) : undefined;
      filter(field);
      move(start);
      show(next);
      set({
        ...draft,
        filter: next?.values.length
          ? { field, equals: next.values[0] }
          : undefined,
      });
      warn("");
    } catch (e) {
      warn(e instanceof Error ? e.message : "Check the filter.");
    }
  }
  return (
    <form
      onSubmit={(e) => {
        e.preventDefault();
        apply(draft);
      }}
    >
      <fieldset className="pivot-fields" disabled={!idle}>
        {(["row", "column", "value"] as const).map((field, index) => (
          <label key={field}>
            {["Rows", "Columns", "Values"][index]}
            <select
              aria-label={["Rows", "Columns", "Values"][index]}
              value={draft[field]}
              onChange={(event) =>
                set({ ...draft, [field]: event.target.value })
              }
            >
              {options}
            </select>
          </label>
        ))}
        <label>
          Summarize by
          <select
            aria-label="Summarize by"
            value={draft.aggregate}
            onChange={(e) =>
              set({
                ...draft,
                aggregate: e.target.value === "sum" ? "sum" : "count",
              })
            }
          >
            <option value="sum">Sum</option>
            <option value="count">Count</option>
          </select>
        </label>
        <label>
          Filter field
          <select
            aria-label="Filter field"
            value={where}
            onChange={(e) => choose(e.target.value)}
          >
            <option value="">All rows</option>
            {options}
          </select>
        </label>
        {where && (
          <label>
            Filter value
            <select
              aria-label="Filter value"
              disabled={!choices?.total}
              value={selected}
              onChange={(e) =>
                set({
                  ...draft,
                  filter: {
                    field: where,
                    equals: values[Number(e.target.value)],
                  },
                })
              }
            >
              {selected < 0 && (
                <option value="-1">
                  {draft.filter ? display(draft.filter.equals) : "No values"}
                </option>
              )}
              {values.map((_, i) => (
                <option value={i} key={i}>
                  {text[i]}
                </option>
              ))}
            </select>
          </label>
        )}
      </fieldset>
      {choices && (
        <Pages
          total={choices.total}
          offset={offset}
          limit={100}
          label="values"
          turn={(next) => choose(where, next)}
        />
      )}
      {error && <p role="alert">{error}</p>}
      <div className="pane-actions">
        <button type="button" onClick={cancel}>
          Cancel
        </button>
        <button
          className="pane-primary"
          disabled={!idle || (!!where && !draft.filter)}
        >
          Apply fields
        </button>
      </div>
    </form>
  );
}

type MatrixPage = { top: number; left: number };
export function PivotMatrix({
  page,
  move,
  report,
  disabled,
  details,
}: {
  report: WorksheetPivotReport;
  disabled: boolean;
  details: (cell: PivotCell, title: string) => void;
  page: MatrixPage;
  move: (page: MatrixPage) => void;
}) {
  const { top, left } = page;
  if (!report.rows.length)
    return <p role="status">No matching rows. Change the filter in Fields.</p>;
  const { row, column } = report.definition;
  const limit = 10,
    width = 6;
  // A refresh may shrink the matrix when a record leaves a group.
  const y = top < report.rows.length ? top : 0;
  const x = left < report.columns.length ? left : 0;
  const rows = report.rows.slice(y, y + limit);
  const columns = report.columns.slice(x, x + width);
  const across = choiceLabels(columns, (key) => report.label(column, key), x);
  const down = choiceLabels(
    rows.map((r) => r.key),
    (key) => report.label(row, key),
    y,
  );
  function amount(cell: PivotCell, group: string) {
    const text = report.display(cell);
    return (
      <button
        type="button"
        disabled={disabled}
        aria-label={group + " · " + text}
        onClick={() => details(cell, group + " · " + text)}
      >
        {text}
      </button>
    );
  }
  return (
    <>
      <div
        className="pivot-scroll"
        tabIndex={0}
        role="region"
        aria-label="Pivot results"
      >
        <table aria-label={row + " by " + column}>
          <thead>
            <tr>
              <th scope="col">{row}</th>
              {across.map((key, i) => (
                <th scope="col" key={i}>
                  {key}
                </th>
              ))}
              <th scope="col">Total</th>
            </tr>
          </thead>
          <tbody>
            {rows.map((entry, i) => (
              <tr key={i}>
                <th scope="row">{down[i]}</th>
                {across.map((col, j) => (
                  <td key={j}>
                    {amount(entry.cells[x + j], down[i] + " · " + col)}
                  </td>
                ))}
                <td>{amount(entry.total, down[i] + " total")}</td>
              </tr>
            ))}
          </tbody>
          <tfoot>
            <tr>
              <th scope="row">Total</th>
              {across.map((col, j) => (
                <td key={j}>{amount(report.totals[x + j], col + " total")}</td>
              ))}
              <td>{amount(report.total, "Grand total")}</td>
            </tr>
          </tfoot>
        </table>
      </div>
      <Pages
        total={report.rows.length}
        offset={y}
        limit={limit}
        label="rows"
        turn={(top) => move({ top, left: x })}
      />
      <Pages
        total={report.columns.length}
        offset={x}
        limit={width}
        label="columns"
        turn={(left) => move({ top: y, left })}
      />
    </>
  );
}

export function PivotRecords({
  pivot,
  report,
  page,
  offset,
  disabled,
  turn,
  jump,
}: {
  pivot: WorksheetPivot;
  report: WorksheetPivotReport;
  page: PivotDetails;
  offset: number;
  disabled: boolean;
  turn: (offset: number) => void;
  jump: (record: SourceRecord) => void;
}) {
  const labels = pivot.fields.map((f) => f.label);
  const label = columnLabels(labels, pivot.range);
  if (!page.total)
    return <p>No contributing records. Blank measures are excluded.</p>;
  return (
    <>
      <Pages
        total={page.total}
        offset={offset}
        limit={20}
        label="records"
        turn={turn}
      />
      <div
        className="pivot-scroll"
        role="region"
        aria-label="Source records"
        tabIndex={0}
      >
        <table aria-label="Contributing rows">
          <thead>
            <tr>
              <th scope="col">Row</th>
              {labels.map((name) => (
                <th key={name} scope="col">
                  {label(name)}
                </th>
              ))}
            </tr>
          </thead>
          <tbody>
            {page.records.map((row) => (
              <tr key={row.id}>
                <th scope="row">
                  <button
                    type="button"
                    disabled={disabled}
                    aria-label={"Go to row " + (row.row + 1)}
                    onClick={() => jump(row)}
                  >
                    {row.row + 1}
                  </button>
                </th>
                {row.values.map((key, i) => (
                  <td key={i}>{report.label(labels[i], key)}</td>
                ))}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </>
  );
}

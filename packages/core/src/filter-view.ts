import { filterRecords, type ColumnFilter } from "./filter.js";
import { selectionBand, reorder, type SelectionBand } from "./selection.js";
import type { Cell } from "./index.js";

/** Raw row in source order. Use a record ID or a stable worksheet coordinate. */
export type FilterRow = Readonly<{
  id: string;
  values: readonly (string | number | boolean | null | undefined)[];
}>;
/** A trusted local projection. Return immutable rows and notify synchronously on changes. */
export interface FilterSource {
  readonly fields: readonly Readonly<{
    field: string;
    type: "number" | "text" | "boolean";
  }>[];
  /** Return authorized records or calculated cells in physical order. */
  read(): readonly FilterRow[];
  /** Notify on every edit including undo, dependency changes and reordering. */
  subscribe(listener: () => void): () => void;
  /** Commit one literal or throw. Omit for read-only access. */
  write?(id: string, field: string, value: string | number | boolean): void;
}
type Sort = Readonly<{ field: string; descending: boolean }>;
/** Parse explicit typed input for a filter or single field. */
export function filterOperand(
  type: FilterSource["fields"][number]["type"],
  text: string,
) {
  if (type === "number") {
    if (!text.trim() || !Number.isFinite(Number(text)))
      throw Error("Enter a number");
    return Number(text);
  }
  if (type === "boolean") {
    if (text !== "true" && text !== "false") throw Error("Enter true or false");
    return text === "true";
  }
  return text;
}
/** Present an opt-in filtered region. Selection uses visible indexes, writes use stable IDs.
 * Filter and sort are blocked during edits. Dispose when the host closes the region.
 */
export function createFilterView(source: FilterSource) {
  const fields = Object.freeze(
    source.fields.map((f) => Object.freeze({ ...f })),
  );
  const keys = fields.map((f) => f.field);
  if (
    !keys.length ||
    keys.some((k) => !k) ||
    new Set(keys).size !== keys.length
  )
    throw Error("Invalid fields");
  let all: readonly FilterRow[] = [],
    rows: readonly FilterRow[] = [],
    filters: readonly ColumnFilter[] = Object.freeze([]),
    sort: Sort | undefined,
    band: SelectionBand | undefined;
  let available = false;
  let version = 0,
    draft: { id: string; column: number; version: number } | undefined,
    disposed = false;
  const listeners = new Set<() => void>();
  function ensure(idle = true) {
    if (disposed) throw Error("Disposed view");
    if (idle && draft) throw Error("Finish the edit first");
  }
  function project(next: readonly ColumnFilter[], order?: Sort) {
    const prior = rows;
    let visible = filterRecords(all, keys, next);
    if (order) {
      const i = keys.indexOf(order.field);
      if (i < 0) throw Error("Unknown field");
      visible = Object.freeze(
        [...visible].sort((a, b) => {
          const x = a.values[i],
            y = b.values[i];
          if (x == null || y == null)
            return Number(x == null) - Number(y == null);
          return (x === y ? 0 : x < y ? -1 : 1) * (order.descending ? -1 : 1);
        }),
      );
    }
    filters = next;
    sort = order;
    rows = visible;
    if (!rows.length) band = undefined;
    else if (!band) band = selectionBand({ row: 0, column: 0 });
    else {
      const { anchor, extent } = band;
      const a = rows.findIndex((r) => r.id === prior[anchor.row].id);
      band =
        a >= 0 && rows.some((r) => r.id === prior[extent.row].id)
          ? reorder(band, prior, rows)
          : selectionBand({
              row: a >= 0 ? a : Math.min(anchor.row, rows.length - 1),
              column: anchor.column,
            });
    }
  }
  function read() {
    version++;
    available = false;
    const input = source.read();
    if (
      new Set(input.map((r) => r.id)).size !== input.length ||
      input.some((r) => !r.id || r.values.length !== keys.length)
    )
      throw Error("Invalid source rows");
    all = Object.freeze([...input]);
    project(filters, sort);
    available = true;
  }
  function snapshot() {
    return Object.freeze({
      fields,
      rows,
      filters,
      sort,
      band,
      total: all.length,
      editing: !!draft,
      editable: !!source.write,
    });
  }
  read();
  let state = snapshot();
  function publish() {
    state = snapshot();
    for (const f of [...listeners]) f();
  }
  const off = source.subscribe(() => {
    if (!disposed) {
      read();
      publish();
    }
  });
  return {
    /** Read visible rows and the current selection. */
    getSnapshot: () => state,
    /** Observe projection changes. */
    subscribe(f: () => void) {
      ensure(false);
      listeners.add(f);
      return () => {
        listeners.delete(f);
      };
    },
    /** Replace a single field predicate after validating its operand. */
    filter(test: ColumnFilter) {
      ensure();
      const type = fields[keys.indexOf(test.field)]?.type;
      if (
        !type ||
        !(
          test.op === "blank" ||
          (test.op === "equals" &&
            typeof test.value === (type === "text" ? "string" : type)) ||
          (test.op === "contains" && type === "text") ||
          ((test.op === "lt" || test.op === "gt") && type === "number")
        )
      )
        throw Error("Invalid operator for field");
      project(
        Object.freeze([
          ...filters.filter((f) => f.field !== test.field),
          Object.freeze({ ...test }),
        ]),
        sort,
      );
      publish();
    },
    /** Remove one predicate or clear all. */
    clear(field?: string) {
      ensure();
      project(
        Object.freeze(
          filters.filter((f) => field !== undefined && f.field !== field),
        ),
        sort,
      );
      publish();
    },
    /** Cycle ascending, descending and source order. */
    sort(field: string) {
      ensure();
      project(
        filters,
        sort?.field === field && sort.descending
          ? undefined
          : Object.freeze({ field, descending: sort?.field === field }),
      );
      publish();
    },
    /** Select or extend by visible position. */
    select(cell: Cell, extend = false) {
      ensure();
      if (
        !Number.isInteger(cell.row) ||
        !Number.isInteger(cell.column) ||
        !rows[cell.row] ||
        !fields[cell.column]
      )
        throw RangeError("Invalid visible cell");
      band = selectionBand(extend && band ? band.anchor : cell, cell);
      publish();
    },
    /** Capture the selected identity until commit or cancel. */
    begin() {
      ensure();
      if (!available) throw Error("Source unavailable");
      if (!band || !source.write) throw Error("Cannot edit");
      const { row, column } = band.extent;
      band = selectionBand({ row, column });
      draft = { id: rows[row].id, column, version };
      publish();
    },
    /** Commit only if no intervening source update occurred. */
    commit(text: string) {
      ensure(false);
      if (!draft || draft.version !== version)
        throw Error("Source changed. Cancel and try again.");
      const { id, column } = draft;
      source.write!(id, keys[column], filterOperand(fields[column].type, text));
      draft = undefined;
      publish();
    },
    /** Discard a pending edit. */
    cancel() {
      ensure(false);
      draft = undefined;
      publish();
    },
    /** Copy visible values only, quoting TSV and protecting formula-like text. */
    copy() {
      ensure();
      if (!band) return "";
      if (band.count > 50000) throw RangeError("Copy up to 50000 cells");
      const left = Math.min(band.anchor.column, band.extent.column),
        right = Math.max(band.anchor.column, band.extent.column);
      const lines: string[] = [];
      const encoder = new TextEncoder();
      let length = 0;
      for (const i of band.rows()) {
        const line = rows[i].values
          .slice(left, right + 1)
          .map((v) => {
            let text = String(v ?? "");
            if (
              typeof v === "string" &&
              /^[\s\uFEFF]*[=+@-]|^[\t\r\n]/u.test(text)
            )
              text = "'" + text;
            return /["\t\r\n]/.test(text)
              ? '"' + text.replaceAll('"', '""') + '"'
              : text;
          })
          .join("\t");
        length += encoder.encode(line).length + (lines.length ? 2 : 0);
        if (length > 1048576) throw RangeError("Copy up to 1 MiB");
        lines.push(line);
      }
      return lines.join("\r\n");
    },
    /** Stop observing source changes. */
    dispose() {
      if (!disposed) {
        disposed = true;
        draft = undefined;
        state = snapshot();
        off();
        listeners.clear();
      }
    },
  };
}
/** Shared JS and React filter presenter. */
export type FilterView = ReturnType<typeof createFilterView>;

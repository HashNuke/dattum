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
    /** A display-only column. Explain why sort, filter and edits are unavailable. */
    blocked?: string;
    /** Optional worksheet column label for physical source addresses. */
    column?: string;
  }>[];
  /** Return authorized records or calculated cells in physical order. */
  read(): readonly FilterRow[];
  /** Notify on every edit including undo, dependency changes and reordering. */
  subscribe(listener: () => void): () => void;
  /** Commit one literal or throw. Omit for read-only access. */
  write?(id: string, field: string, value: string | number | boolean): void;
  /** Render one visible cell. Comparisons and edits always use raw row values. */
  display?(row: FilterRow, column: number): string;
  /** Replace the default raw TSV writer with the host's authorized serializer.
   * Quote delimiters and protect formula-like text. Output is limited to 1 MiB.
   * Inputs are visible IDs in copy order and inclusive zero-based field indexes. */
  copy?(ids: readonly string[], left: number, right: number): string;
  /** On refresh failure discard rows and drafts permanently, preserving the reason.
   * By default the error propagates and a later successful refresh can recover. */
  readonly retireOnError?: boolean;
  /** Return true if the owning document was closed without notifying listeners. */
  closed?(): boolean;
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
  let available = false,
    writing = false,
    reason = "",
    notice = "";
  let version = 0,
    draft: { id: string; column: number; version: number } | undefined,
    disposed = false;
  const listeners = new Set<() => void>();
  function ensure(idle = true) {
    if (disposed) throw Error("Disposed view");
    checkClosed();
    if (reason) throw Error(reason);
    if (writing) throw Error("Edit in progress");
    if (!available) throw Error("Source unavailable");
    if (idle && draft) throw Error("Finish the edit first");
  }
  function checkField(field: string) {
    const current = fields[keys.indexOf(field)];
    if (!current) throw Error("Unknown field");
    if (current.blocked) throw Error(current.blocked);
    return current;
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
          const aBlank = x == null || x === "";
          const bBlank = y == null || y === "";
          if (aBlank || bBlank) return Number(aBlank) - Number(bBlank);
          return (x === y ? 0 : x < y ? -1 : 1) * (order.descending ? -1 : 1);
        }),
      );
    }
    notice = "";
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
    const reading = ++version;
    const valid = available;
    available = false;
    const input = source.read();
    // A synchronous host callback may refresh again or close the view.
    if (disposed || reason || reading !== version) return;
    // A source can reuse an immutable collection after a display-only change.
    // Still advance the version to reject a write based on an older document.
    if (valid && input === all) {
      available = true;
      return;
    }
    if (
      new Set(input.map((r) => r.id)).size !== input.length ||
      input.some((r) => !r.id || r.values.length !== keys.length)
    )
      throw Error("Invalid source rows");
    all = Object.isFrozen(input) ? input : Object.freeze([...input]);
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
      editable: !!source.write && !disposed && !reason,
      status: disposed
        ? ("disposed" as const)
        : reason
          ? ("retired" as const)
          : ("live" as const),
      reason,
      notice,
    });
  }
  read();
  let state = snapshot();
  function publish() {
    state = snapshot();
    for (const f of [...listeners]) {
      if (!listeners.has(f)) continue;
      try {
        f();
      } catch (error) {
        // A renderer cannot roll back a write that the host already accepted.
        console.error("Filter subscription failed", error);
      }
    }
  }
  function retire(message: string) {
    reason = message || "Source unavailable";
    draft = band = sort = undefined;
    all = rows = filters = Object.freeze([]);
    notice = "";
  }
  function checkClosed() {
    if (!disposed && !reason && source.closed?.()) {
      retire("Source closed");
      state = snapshot();
    }
  }
  const off = source.subscribe(() => {
    if (!disposed && !reason) {
      const reading = version + 1;
      try {
        read();
      } catch (error) {
        if (reading !== version || disposed || reason) return;
        if (!source.retireOnError) throw error;
        retire(error instanceof Error ? error.message : "Source unavailable");
      }
      if (!writing && reading === version && !disposed) publish();
    }
  });
  return {
    /** Read visible rows and the current selection. */
    getSnapshot() {
      checkClosed();
      return state;
    },
    /** Read presentation text for one visible position. */
    display(row: number, column: number) {
      ensure(false);
      const current = rows[row];
      if (!current || !fields[column] || !Number.isInteger(column))
        throw RangeError("Invalid visible cell");
      const before = state;
      const text =
        source.display?.(current, column) ??
        String(current.values[column] ?? "");
      ensure(false);
      if (before !== state) throw Error("Source changed");
      return text;
    },
    /** Observe projection changes. */
    subscribe(f: () => void) {
      ensure(false);
      listeners.add(f);
      return () => {
        listeners.delete(f);
      };
    },
    /** Replace a single field predicate after validating its operand. */
    filter(input: ColumnFilter) {
      const test = Object.freeze({ ...input });
      ensure();
      const { type } = checkField(test.field);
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
        Object.freeze([...filters.filter((f) => f.field !== test.field), test]),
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
      checkField(field);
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
      if (!band || !source.write) throw Error("Cannot edit");
      const { row, column } = band.extent;
      checkField(keys[column]);
      notice = "";
      band = selectionBand({ row, column });
      draft = { id: rows[row].id, column, version };
      publish();
    },
    /** Commit only if no intervening source update occurred. */
    commit(text: string) {
      ensure(false);
      if (!draft || draft.version !== version)
        throw Error("Source changed. Cancel and try again.");
      const { id, column, version: base } = draft;
      writing = true;
      try {
        source.write!(
          id,
          keys[column],
          filterOperand(fields[column].type, text),
        );
        draft = undefined;
        if (!disposed && !reason && !rows.some((row) => row.id === id))
          notice = "Edited row " + id + " is hidden by the filters.";
      } finally {
        writing = false;
        // A write can synchronously refresh the source. Announce the final
        // projection and editor together, even if a refresh retired the view.
        if (!disposed && (!draft || version !== base)) publish();
      }
    },
    /** Discard a pending edit. */
    cancel() {
      if (disposed || reason || !draft) return;
      if (writing) throw Error("Edit in progress");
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
      if (source.copy) {
        const before = state;
        const text = source.copy(
          Array.from(band.rows(), (i) => rows[i].id),
          left,
          right,
        );
        ensure();
        if (state !== before) throw Error("Selection changed");
        if (
          text.length > 1048576 ||
          new TextEncoder().encode(text).length > 1048576
        )
          throw RangeError("Copy up to 1 MiB");
        return text;
      }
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
        retire("Disposed view");
        state = snapshot();
        off();
        listeners.clear();
      }
    },
  };
}
/** Shared JS and React filter presenter. */
export type FilterView = ReturnType<typeof createFilterView>;

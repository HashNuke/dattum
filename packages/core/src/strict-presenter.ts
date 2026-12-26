import { localFormats, writable } from "./formatters.js";
import { selectionBand, reorder, type SelectionBand } from "./selection.js";
import { RESET_SORT_COMMAND, type Field } from "./index.js";
import { measure } from "./paste.js";
import {
  parseField,
  formatField,
  type FieldIssue,
  type FieldValue,
} from "./schema.js";
import type { RecordSession, FieldWrite } from "./strict-grid.js";

/** A record editor controller. Drafts are pinned to an ID, field and revision until committed or cancelled.
 * Dispose it when the last view detaches. An empty table has no active field.
 */
export function createRecordPresenter(grid: RecordSession) {
  let target: Field | undefined;
  let band: SelectionBand | undefined;
  let pending: { text: string; revision: number } | undefined;
  let error: FieldIssue | undefined;
  let disposed = false;
  const listeners = new Set<() => void>();
  const formats = localFormats(grid, refresh);
  function active() {
    writable(grid);
    if (disposed) throw Error("Presenter disposed");
  }
  function snapshot() {
    const state = grid.getState();
    let index = state.rows.findIndex((row) => row.id === target?.id);
    let columnIndex = state.columns.findIndex((c) => c.field === target?.field);
    if (index < 0 || columnIndex < 0) {
      index = state.rows.length ? 0 : -1;
      columnIndex = 0;
      target =
        index < 0
          ? undefined
          : Object.freeze({
              id: state.rows[index].id,
              field: state.columns[0].field,
            });
      pending = undefined;
      band = undefined;
    }
    band ??= selectionBand({ row: index, column: columnIndex });
    const column = state.columns[columnIndex];
    const value = target ? state.rows[index][column.field] : undefined;
    return Object.freeze({
      state,
      format: formats.format,
      band,
      target,
      index,
      columnIndex,
      column,
      value,
      display:
        value === undefined || !target
          ? ""
          : formats.format(target, value, formatField(column, value)),
      error,
      draft: pending?.text,
      canUndo: !pending && state.canUndo,
      canRedo: !pending && state.canRedo,
    });
  }
  let view = snapshot();
  function refresh() {
    view = snapshot();
    for (const notify of [...listeners]) notify();
  }
  const release = grid.subscribe(() => {
    band = reorder(view.band, view.state.rows, grid.getState().rows);
    refresh();
  });
  function cancel() {
    active();
    pending = undefined;
    error = undefined;
    refresh();
  }
  function reject(issue: FieldIssue) {
    error = Object.freeze(issue);
    refresh();
    return false;
  }
  function write(writes: FieldWrite[], revision = view.state.revision) {
    const draft = pending;
    pending = undefined;
    error = undefined;
    const result = grid.apply(revision, writes);
    if (!result.ok) {
      pending = draft;
      return reject(result.error);
    }
    if (!result.affected.length) refresh();
    return true;
  }
  function select(next: Field) {
    active();
    if (
      !view.state.rows.some((r) => r.id === next.id) ||
      !view.state.columns.some((c) => c.field === next.field)
    )
      throw Error("Unknown field target");
    if (
      target?.id === next.id &&
      target.field === next.field &&
      band?.count === 1
    )
      return;
    band = undefined;
    target = Object.freeze({ id: next.id, field: next.field });
    cancel();
  }
  function extend(next: Field) {
    active();
    if (pending) return;
    const row = view.state.rows.findIndex((r) => r.id === next.id),
      column = view.state.columns.findIndex((c) => c.field === next.field);
    if (row < 0 || column < 0) throw Error("Unknown field target");
    band = selectionBand(view.band.anchor, { row, column });
    refresh();
  }
  function choose(value: FieldValue) {
    active();
    return !!target && write([{ ...target, value }], pending?.revision);
  }
  return {
    formatters: formats.api,
    /** Get the immutable control state, display value and current typed record. */
    getSnapshot: () => view,
    /** Project up to 20 records and 12 columns, retaining the current origin while the target is visible. */
    project(origin = { row: 0, column: 0 }) {
      active();
      const { state, band } = view;
      const { row: index, column: columnIndex } = band.extent;
      const row = Math.max(0, Math.min(origin.row, index), index - 19);
      const column = Math.max(
        0,
        Math.min(origin.column, columnIndex),
        columnIndex - 11,
      );
      const columns = state.columns.slice(column, column + 12);
      const rows = state.rows.slice(row, row + 20).map((record, i) => ({
        id: record.id,
        cells: columns.map((c, j) => ({
          field: c.field,
          text: view.format(
            { id: record.id, field: c.field },
            record[c.field],
            formatField(c, record[c.field]),
          ),
          selected:
            band.edges({ row: row + i, column: column + j }) !== undefined,
          active: index === row + i && columnIndex === column + j,
          edges: band.edges({ row: row + i, column: column + j }),
        })),
      }));
      return { origin: { row, column }, columns, rows };
    },
    /** Listen for changes until cleanup. */
    subscribe(listener: () => void) {
      active();
      listeners.add(listener);
      return () => {
        listeners.delete(listener);
      };
    },
    /** Select by stable identity. Changing targets abandons the current draft. */
    select,
    /** Extend from the selected record to another in visible order. */
    extend,
    /** Move by a row and column offset in sorted order. */
    move(rows: number, columns: number, expand = false) {
      active();
      if (pending) return;
      const row = view.state.rows[view.band.extent.row + rows],
        column = view.state.columns[view.band.extent.column + columns];
      if (row && column)
        (expand ? extend : select)({ id: row.id, field: column.field });
    },
    /** Save unparsed text and the revision at which typing began. */
    input(text: string) {
      active();
      if (!target) return;
      pending = { text, revision: pending?.revision ?? view.state.revision };
      error = undefined;
      refresh();
    },
    /** Validate draft text without losing rejected input. */
    commit() {
      active();
      if (!pending || !target) return false;
      let value: FieldValue;
      try {
        value = parseField(view.column, pending.text);
      } catch {
        return reject({
          ...target,
          operationIndex: 0,
          expected: view.column.type,
          code: "invalidText",
        });
      }
      return choose(value);
    },
    /** Write a canonical option, checkbox or date value. */
    choose,
    /** Clear a nullable field. Required fields reject the change. */
    clear: () => choose(null),
    /** Discard any rejected draft and diagnostic. */
    cancel,
    /** Paste plain TSV in current view order. Empty fields request null. */
    paste(source: string) {
      active();
      if (pending || !target) return false;
      if (view.band.disjoint)
        return reject({
          ...target,
          expected: "contiguous records",
          code: "disjoint",
        });
      const { state } = view;
      const index = view.band.top,
        columnIndex = Math.min(view.columnIndex, view.band.extent.column);
      let shape;
      try {
        shape = measure(source);
      } catch {
        return reject({
          ...target,
          expected: "rectangular TSV",
          code: "paste",
        });
      }
      const width = Math.abs(view.columnIndex - view.band.extent.column) + 1;
      if (
        view.band.count > 1 &&
        (shape.columns !== width || shape.rows * width !== view.band.count)
      )
        return reject({
          ...target,
          expected: "selection dimensions",
          code: "paste",
        });
      if (
        index + shape.rows > state.rows.length ||
        columnIndex + shape.columns > state.columns.length
      )
        return reject({
          ...target,
          expected: "existing records",
          code: "bounds",
        });
      const writes: FieldWrite[] = [];
      for (const [i, line] of shape.text.split("\n").entries()) {
        for (const [j, text] of line.split("\t").entries()) {
          const column = state.columns[columnIndex + j];
          const id = state.rows[index + i].id,
            field = column.field;
          try {
            writes.push({
              id,
              field,
              value: text === "" ? null : parseField(column, text),
            });
          } catch {
            return reject({
              id,
              field,
              expected: column.type,
              operationIndex: writes.length,
              code: "invalidText",
            });
          }
        }
      }
      return write(writes);
    },
    /** Sort by field while retaining the current record target. */
    sort(field: string) {
      active();
      if (view.state.sort?.field === field && view.state.sort.descending)
        return grid.dispatchCommand(RESET_SORT_COMMAND, undefined);
      return grid.sort(
        field,
        view.state.sort?.field === field && !view.state.sort.descending,
      );
    },
    /** Undo one accepted batch when no draft is pending. */
    undo() {
      active();
      if (view.canUndo) {
        error = undefined;
        grid.undo();
      }
    },
    /** Redo one accepted batch when no draft is pending. */
    redo() {
      active();
      if (view.canRedo) {
        error = undefined;
        grid.redo();
      }
    },
    /** Detach all listeners. */
    dispose() {
      formats.dispose();
      disposed = true;
      release();
      listeners.clear();
    },
  };
}
/** A host-owned strict record presenter shared with plain JS and React views. */
export type RecordPresenter = ReturnType<typeof createRecordPresenter>;

import { writable } from "./formatters.js";
import {
  changeFeed,
  type ChangeSource,
  type ChangeSet,
  type ValueChange,
} from "./changes.js";
import { commands } from "./commands.js";
import {
  createCommand,
  SET_FIELD_COMMAND,
  SORT_COMMAND,
  RESET_SORT_COMMAND,
  type Field,
  type Editor,
} from "./index.js";
import {
  validateRecords,
  failure,
  issue,
  type FieldFailure,
  type FieldValue,
  type FieldIssue,
  type StrictColumn,
  type StrictRecord,
} from "./schema.js";

type OptionalKeys<C extends readonly StrictColumn[]> = Extract<
  C[number],
  { nullable: true }
>["field"];
type InputRow<C extends readonly StrictColumn[]> = {
  readonly id: string;
} & Omit<StrictRecord<C>, OptionalKeys<C>> &
  Partial<Pick<StrictRecord<C>, OptionalKeys<C>>>;
/** Opt into canonical typed fields. Literal column declarations drive getField and setField inference. */
export type StrictConfig<
  C extends readonly StrictColumn[] = readonly StrictColumn[],
> = Readonly<{
  strict: true;
  columns: C;
  rows: readonly InputRow<NoInfer<C>>[];
}>;
/** A canonical update with a stable record identity. */
export type FieldWrite = Field & Readonly<{ value: FieldValue }>;
/** Synchronous command for canonical field writes. Validation failure returns false. */
export const SET_TYPED_FIELD_COMMAND =
  /* @__PURE__ */ createCommand<FieldWrite>("setTypedField");
/** A committed record batch or one diagnostic. No-ops have no affected fields. */
export type FieldResult =
  | FieldFailure
  | Readonly<{ ok: true; revision: number; affected: readonly Field[] }>;
/** A record snapshot in view order. Sorting alone does not publish a data revision. */
export type StrictSnapshot = Readonly<{
  kind: "strictTable";
  columns: readonly StrictColumn[];
  rows: readonly StrictRecord[];
  revision: number;
  schemaRevision: number;
  sort?: Readonly<{ field: string; descending: boolean }>;
  canUndo: boolean;
  canRedo: boolean;
}>;
/** Framework-independent record operations shared by fixed and dynamic grids. */
export interface RecordSession
  extends
    ChangeSource,
    Pick<Editor, "subscribe" | "registerCommand" | "dispatchCommand"> {
  /** Read immutable records in current sort order. */
  getState(): StrictSnapshot;
  /** Apply a canonical batch at the indicated revision. Reject all writes on one invalid field. */
  apply(revision: number, writes: readonly FieldWrite[]): FieldResult;
  /** Sort, preserving source order for ties and putting nulls last. */
  sort(field: string, descending?: boolean): boolean;
  /** Undo one data transaction. */
  undo(): boolean;
  /** Redo the latest undone transaction. */
  redo(): boolean;
}
type Key<C extends readonly StrictColumn[]> = C[number]["field"];
type Input<C extends readonly StrictColumn[]> = {
  [K in Key<C>]: { id: string; field: K; value: StrictRecord<C>[K] };
}[Key<C>];
/** A grid whose field types stay fixed for its lifetime. */
export interface StrictGrid<
  C extends readonly StrictColumn[] = readonly StrictColumn[],
> extends RecordSession {
  /** Read a canonical value. Throws for an unknown record or field. */
  getField<K extends Key<C>>(target: {
    id: string;
    field: K;
  }): StrictRecord<C>[K];
  /** Validate and replace one canonical value. */
  setField(write: Input<C>): FieldResult;
}

type Data = Readonly<{
  columns: readonly StrictColumn[];
  rows: readonly StrictRecord[];
}>;
function compare(
  c: StrictColumn,
  a: FieldValue,
  b: FieldValue,
  descending: boolean,
) {
  if (a === b) return 0;
  if (a === null || b === null) return a === null ? 1 : -1;
  const order =
    c.type === "singleSelect"
      ? c.options.findIndex((o) => o.id === a) -
        c.options.findIndex((o) => o.id === b)
      : a < b
        ? -1
        : 1;
  return descending ? -order : order;
}
/** Raised before a grid opens. Read issue for a stable error code and source location. */
export class SchemaError extends Error {
  constructor(readonly issue: FieldIssue) {
    super("Invalid record configuration (" + issue.code + ")");
  }
}

export function records(config: { columns: unknown; rows: unknown }) {
  const checked = validateRecords(config.columns, config.rows);
  if (!checked.ok) throw new SchemaError(checked.error);
  let data: Data = checked;
  const indices = new Map(data.rows.map((r, i) => [r.id, i]));
  const feed = changeFeed();
  type Entry = { data: Data; affected?: readonly Field[] };
  const past: Entry[] = [],
    future: Entry[] = [];
  const listeners = new Set<() => void>();
  let revision = 0,
    schemaRevision = 0,
    sort: StrictSnapshot["sort"];
  function snapshot(): StrictSnapshot {
    const key = sort;
    const c = key && data.columns.find((c) => c.field === key.field);
    const rows =
      c && key
        ? Object.freeze(
            [...data.rows].sort((a, b) =>
              compare(c, a[c.field], b[c.field], key.descending),
            ),
          )
        : data.rows;
    return Object.freeze({
      kind: "strictTable",
      columns: data.columns,
      rows,
      revision,
      schemaRevision,
      sort,
      canUndo: !!past.length,
      canRedo: !!future.length,
    });
  }
  let state = snapshot();
  function publish(before?: Entry, origin: ChangeSet["origin"] = "apply") {
    state = snapshot();
    if (before && feed.active()) {
      const prior = before.data;
      const changes: ValueChange[] = [];
      function add({ id, field }: Field) {
        const index = indices.get(id)!;
        const previous = prior.rows[index][field],
          value = data.rows[index][field];
        if (previous !== value) changes.push({ id, field, previous, value });
      }
      // Ordinary edits and their history entries carry only touched keys.
      // A schema conversion can change every value in the converted field.
      if (before.affected) before.affected.forEach(add);
      else
        data.rows.forEach((row, i) => {
          if (row !== prior.rows[i])
            for (const c of data.columns) add({ id: row.id, field: c.field });
        });
      feed.emit({
        revision,
        origin,
        changes,
        schema:
          prior.columns !== data.columns
            ? { previous: prior.columns, value: data.columns }
            : undefined,
      });
    }
    for (const notify of [...listeners])
      try {
        notify();
      } catch (error) {
        console.error("Record subscription failed", error);
      }
  }
  function history(from: Entry[], to: Entry[]) {
    writable(grid);
    const next = from.pop();
    if (!next) return false;
    const before = { data, affected: next.affected };
    to.push(before);
    if (next.data.columns !== data.columns) schemaRevision++;
    data = next.data;
    revision++;
    publish(before, from === past ? "undo" : "redo");
    return true;
  }
  function apply(base: number, writes: readonly FieldWrite[]): FieldResult {
    writable(grid);
    if (base !== revision)
      return failure("stale", "revision", "current revision");
    if (!Array.isArray(writes) || writes.length > 10000)
      return failure("size", "writes", "up to 10000 writes");
    const seen = new Set<string>(),
      changed = new Map<number, Record<string, FieldValue>>();
    const affected: Field[] = [];
    for (
      let operationIndex = 0;
      operationIndex < writes.length;
      operationIndex++
    ) {
      const write = writes[operationIndex];
      if (
        !write ||
        typeof write.id !== "string" ||
        typeof write.field !== "string"
      )
        return failure("target", "field", "record and field", {
          operationIndex,
        });
      const { id, field, value } = write;
      const index = indices.get(id),
        location = { operationIndex, id };
      if (index === undefined)
        return failure("unknownRecord", field, "known record", location);
      const c = data.columns.find((c) => c.field === field);
      if (!c) return failure("unknownField", field, "known field", location);
      const key = JSON.stringify([id, field]);
      if (seen.has(key))
        return failure("duplicate", field, "one write", location);
      seen.add(key);
      const code = issue(c, value);
      if (code) return failure(code, field, c.type, location);
      const row = data.rows[index];
      if (row[field] === value) continue;
      if (!changed.has(index))
        changed.set(index, Object.assign(Object.create(null), row));
      changed.get(index)![field] = value === 0 ? 0 : value;
      affected.push(Object.freeze({ id, field }));
    }
    if (base !== revision)
      return failure("stale", "revision", "current revision");
    const before = { data, affected };
    if (changed.size) {
      const rows = data.rows.slice();
      for (const [index, row] of changed)
        rows[index] = Object.freeze(row) as StrictRecord;
      past.push(before);
      if (past.length > 50) past.shift();
      future.length = 0;
      data = { columns: data.columns, rows: Object.freeze(rows) };
      revision++;
    }
    const result = Object.freeze({
      ok: true as const,
      revision,
      affected: Object.freeze(affected),
    });
    if (changed.size) publish(before);
    return result;
  }
  const grid: StrictGrid = {
    ...commands(() => writable(grid)),
    subscribeChanges: feed.subscribeChanges,
    getChangeRevision: () => revision,
    getState: () => state,
    subscribe(listener) {
      listeners.add(listener);
      return () => {
        listeners.delete(listener);
      };
    },
    getField({ id, field }) {
      const index = indices.get(id);
      if (
        index === undefined ||
        field === "id" ||
        !Object.hasOwn(data.rows[index], field)
      )
        throw Error("Unknown field target");
      return data.rows[index][field];
    },
    setField: (write) => apply(revision, [write]),
    apply,
    sort(field, descending = false) {
      writable(grid);
      if (
        !data.columns.some((c) => c.field === field) ||
        typeof descending !== "boolean"
      )
        return false;
      sort = Object.freeze({ field, descending });
      publish();
      return true;
    },
    undo: () => history(past, future),
    redo: () => history(future, past),
  };
  grid.registerCommand(RESET_SORT_COMMAND, () => {
    if (sort) {
      sort = undefined;
      publish();
    }
    return true;
  });
  grid.registerCommand(SORT_COMMAND, ({ field, descending }) =>
    grid.sort(field, descending),
  );
  grid.registerCommand(SET_FIELD_COMMAND, (w) => grid.setField(w).ok);
  grid.registerCommand(SET_TYPED_FIELD_COMMAND, (w) => grid.setField(w).ok);
  return {
    grid,
    source: () => data,
    replace(base: StrictSnapshot, next: Data) {
      writable(grid);
      if (base.revision !== revision || base.schemaRevision !== schemaRevision)
        throw Error("Stale conversion");
      if (
        next.rows.every((r, i) => r === data.rows[i]) &&
        JSON.stringify(data.columns) === JSON.stringify(next.columns)
      )
        return revision;
      // A replacement may change field types, never the source ordering or identities.
      if (
        next.rows.length !== data.rows.length ||
        next.rows.some((r, i) => r.id !== data.rows[i].id)
      )
        throw Error("Record identity changed");
      const before = { data };
      past.push(before);
      if (past.length > 50) past.shift();
      future.length = 0;
      data = next;
      schemaRevision++;
      const committed = ++revision;
      publish(before, "schema");
      return committed;
    },
  };
}

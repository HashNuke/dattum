import type { SourceRecord, TableSnapshot, TableView } from "./table-source.js";

/** A typed grouping key. Missing values form their own group. */
export type PivotKey = SourceRecord["values"][number];
/** Single-measure cross-tab with an optional independent equality filter. */
export type PivotDefinition = Readonly<{
  row: string;
  column: string;
  value: string;
  aggregate: "sum" | "count";
  filter?: Readonly<NonNullable<TableView["filter"]>>;
}>;
/** A result with the exact source records contributing to it, excluding empty measures. */
export type PivotCell = Readonly<{ value: number; ids: readonly string[] }>;
/** Immutable local report. Compare revision with its source before drill-down or export. */
export type PivotReport = Readonly<{
  revision: number;
  source: string;
  definition: PivotDefinition;
  columns: readonly PivotKey[];
  rows: readonly Readonly<{
    key: PivotKey;
    cells: readonly PivotCell[];
    total: PivotCell;
  }>[];
  totals: readonly PivotCell[];
  total: PivotCell;
}>;
type Bucket = { value: number; ids: string[] };
function bucket(): Bucket {
  return { value: 0, ids: [] };
}
function seal(b: Bucket): PivotCell {
  Object.freeze(b.ids);
  return Object.freeze(b);
}
function ordered(keys: Iterable<PivotKey>) {
  return Object.freeze(
    Array.from(keys).sort((a, b) => {
      if (a === b) return 0;
      if (a === undefined) return 1;
      if (b === undefined) return -1;
      if (typeof a !== typeof b) return typeof a < typeof b ? -1 : 1;
      return a < b ? -1 : 1;
    }),
  );
}
function valid(key: PivotKey) {
  return (
    key === undefined ||
    typeof key === "boolean" ||
    typeof key === "string" ||
    Number.isFinite(key)
  );
}
/**
 * Aggregate a complete trusted table snapshot. Authorize the entire source
 * before calling. This local function exposes contributing IDs. Obtain a fresh
 * source.read() for refresh. Partial views fail instead of silently undercounting.
 * @example
 * const report = buildPivot(source.read(), {
 *   row: "Region", column: "Product", value: "Amount", aggregate: "sum"
 * });
 */
export function buildPivot(
  input: TableSnapshot,
  definition: PivotDefinition,
): PivotReport {
  return aggregatePivot(input, definition);
}

// Range reports have neither a named workbook binding nor a product
// definition. Keep the same completeness, identity and group limits for both.
type PivotInput = Pick<TableSnapshot, "records" | "revision"> & {
  table: Pick<
    TableSnapshot["table"],
    "name" | "row" | "rows" | "columns" | "fields" | "ids"
  >;
};
export function aggregatePivot(
  input: PivotInput,
  definition: PivotDefinition,
): PivotReport {
  const {
    row: rowField,
    column: columnField,
    value,
    aggregate,
    filter: condition,
  } = definition;
  const spec = Object.freeze({
    row: rowField,
    column: columnField,
    value,
    aggregate,
    filter:
      condition &&
      Object.freeze({ field: condition.field, equals: condition.equals }),
  });
  const { records, table, revision } = input;
  if (
    records.length !== table.rows - 1 ||
    records.length !== table.ids.length ||
    records.length > 100000
  )
    throw Error("Incomplete pivot source");
  const field = (key: string) => {
    const i = table.fields.indexOf(key);
    if (i < 0) throw Error("Unknown pivot field");
    return i;
  };
  const row = field(spec.row),
    column = field(spec.column),
    measure = field(spec.value),
    filter = spec.filter ? field(spec.filter.field) : -1;
  if (new Set([row, column, measure]).size !== 3)
    throw Error("Choose three distinct pivot fields");
  if (spec.aggregate !== "sum" && spec.aggregate !== "count")
    throw Error("Invalid aggregation");
  if (
    spec.filter &&
    (!valid(spec.filter.equals) || spec.filter.equals === undefined)
  )
    throw Error("Invalid pivot filter");
  const rows = new Map<
      PivotKey,
      { cells: Map<PivotKey, Bucket>; total: Bucket }
    >(),
    columns = new Map<PivotKey, Bucket>(),
    grand = bucket(),
    seen = new Set<string>(),
    physical: SourceRecord[] = new Array(records.length);
  // Sparse accumulation first. Bound the rectangular projection before allocating cells.
  for (const record of records) {
    const { values, row: at, id } = record;
    if (
      !id ||
      table.ids[at - table.row - 1] !== id ||
      seen.has(id) ||
      values.length !== table.columns ||
      !values.every(valid)
    )
      throw Error("Invalid pivot record");
    seen.add(id);
    physical[at - table.row - 1] = record;
  }
  // Floating point addition and drill-down order must be independent of view sorting.
  for (const { values, id } of physical) {
    if (spec.filter && values[filter] !== spec.filter.equals) continue;
    const r = values[row],
      c = values[column],
      v = values[measure];
    let line = rows.get(r);
    if (!line) {
      line = { cells: new Map(), total: bucket() };
      rows.set(r, line);
    }
    let subtotal = columns.get(c);
    if (!subtotal) {
      subtotal = bucket();
      columns.set(c, subtotal);
    }
    if (
      rows.size * columns.size > 65536 ||
      rows.size > 4096 ||
      columns.size > 256
    )
      throw Error("Pivot group limit exceeded");
    if (v === undefined || v === "") continue;
    const amount = spec.aggregate === "count" ? 1 : v;
    if (typeof amount !== "number") throw Error("Sum requires numeric values");
    let cell = line.cells.get(c);
    if (!cell) {
      cell = bucket();
      line.cells.set(c, cell);
    }
    for (const target of [cell, subtotal, line.total, grand]) {
      target.value += amount;
      if (!Number.isFinite(target.value)) throw Error("Pivot overflow");
      target.ids.push(id);
    }
  }
  const keys = ordered(columns.keys()),
    empty = seal(bucket());
  return Object.freeze({
    revision,
    source: table.name,
    definition: spec,
    columns: keys,
    rows: Object.freeze(
      ordered(rows.keys()).map((key) => {
        const line = rows.get(key)!;
        return Object.freeze({
          key,
          total: seal(line.total),
          cells: Object.freeze(
            keys.map((c) => {
              const b = line.cells.get(c);
              return b ? seal(b) : empty;
            }),
          ),
        });
      }),
    ),
    totals: Object.freeze(keys.map((c) => seal(columns.get(c)!))),
    total: seal(grand),
  });
}

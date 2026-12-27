import { createFormulaReader } from "@dattum/formulas";
import { ownWorkbook, type Workbook } from "./workbook.js";
import { calculationSource, formulaSnapshot } from "./calculation.js";
import type { WorkbookEditor } from "./transactions.js";
import { tableByName, type WorkbookTable } from "./tables.js";
import type { AgentTable } from "./agent-reader.js";

/** A current calculated source row. Missing or errored operands abort the read. */
export type SourceRecord = Readonly<{
  id: string;
  row: number;
  values: readonly (string | boolean | number | undefined)[];
}>;
/** A revision-bound tabular input to local aggregates. */
export type TableSnapshot = Readonly<{
  revision: number;
  table: WorkbookTable;
  records: readonly SourceRecord[];
}>;
/** Presentation-only ordering and equality filter. No worksheet rows move. */
export type TableView = Readonly<{
  sort?: { field: string; descending: boolean };
  filter?: { field: string; equals: string | number | boolean };
}>;
function index(t: WorkbookTable, field: string) {
  const i = t.fields.indexOf(field);
  if (i === -1) throw Error("Unknown field");
  return i;
}
// Both sources resolve the same stable record IDs and calculated values.
// Filtering and sorting belong to the live view only.
function projectTable(
  t: WorkbookTable,
  revision: number,
  calc: ReturnType<typeof createFormulaReader>,
  sort?: TableView["sort"],
  filter?: TableView["filter"],
): TableSnapshot {
  const records: SourceRecord[] = [];
  const by = sort ? index(t, sort.field) : -1,
    where = filter ? index(t, filter.field) : -1;
  for (const [i, id] of t.ids.entries()) {
    const row = t.row + 1 + i;
    const values = t.fields.map((_, j) => {
      const v = calc.read({ sheetId: t.sheetId, row, column: t.column + j });
      if (typeof v === "object") throw Error("Errored table cell");
      return v;
    });
    if (filter && values[where] !== filter.equals) continue;
    records.push(Object.freeze({ id, row, values: Object.freeze(values) }));
  }
  if (sort)
    records.sort((a, b) => {
      const x = a.values[by],
        y = b.values[by];
      if (x === y) return a.row - b.row;
      if (x === undefined) return 1;
      if (y === undefined) return -1;
      if (typeof x !== typeof y) throw Error("Mixed sort values");
      return (x < y ? -1 : 1) * (sort.descending ? -1 : 1);
    });
  return Object.freeze({
    revision,
    table: t,
    records: Object.freeze(records),
  });
}

/**
 * Calculate one named table in worksheet order from a trusted workbook.
 * The name is case-insensitive. The returned records are immutable and
 * retain the document revision and stable IDs at the time of the read.
 * Evaluates formulas, including references to hidden worksheets. Never
 * substitutes saved results. Throws on unknown tables and cell errors.
 *
 * Authorize access to the entire workbook before calling this function.
 * Use createTableSource for repeated reads on a live editor.
 * @example
 * ```ts
 * const sales = readTableSnapshot(workbook, "SalesData");
 * const rows = sales.records.map(record => record.values);
 * ```
 */
export function readTableSnapshot(
  snapshot: Workbook,
  name: string,
): TableSnapshot {
  const book = ownWorkbook(snapshot);
  const table = tableByName(book, name);
  const calc = createFormulaReader(formulaSnapshot(book));
  try {
    return projectTable(table, book.revision, calc);
  } finally {
    calc.dispose();
  }
}

/**
 * Open a trusted named source. Reads use current calculated values, never
 * imported caches. Recreate agent bindings after table shape changes. Dispose
 * when the host closes the source to release its calculation subscription.
 */
export function createTableSource(editor: WorkbookEditor, name: string) {
  let disposed = false;
  const table = () => {
    if (disposed) throw Error("Table source disposed");
    return tableByName(editor.getWorkbook(), name);
  };
  table();
  const calc = createFormulaReader(calculationSource(editor));
  function read({ sort, filter }: TableView = {}): TableSnapshot {
    const t = table(),
      revision = editor.getChangeRevision();
    const result = projectTable(t, revision, calc, sort, filter);
    if (revision !== editor.getChangeRevision())
      throw Error("Stale table read");
    return result;
  }
  return {
    /** Read current calculated records with optional view-only sort and filter. */
    read,
    /** Return a literal-only mapping for an independently authorized reader. */
    binding(): AgentTable {
      const { name: id, sheetId, row, column, rows, fields } = table();
      return Object.freeze({
        id,
        sheetId,
        row,
        column,
        rows: rows - 1,
        fields,
      });
    },
    /** Edit the stable source record at the specified revision regardless of view order. */
    edit(
      revision: number,
      id: string,
      field: string,
      value: string | number | boolean,
    ) {
      const t = table(),
        i = t.ids.indexOf(id);
      if (i < 0) throw Error("Unknown record");
      return editor.apply(revision, [
        {
          sheetId: t.sheetId,
          row: t.row + i + 1,
          column: t.column + index(t, field),
          value,
        },
      ]);
    },
    /** Sum a TableName[Column] reference. Optionally restrict it to a fixed number of original rows. */
    sum(reference: string, limit?: number) {
      const m = /^([^[]+)\[([^\]]+)\]$/.exec(reference);
      const t = table();
      if (
        !m ||
        m[1].toUpperCase() !== t.name.toUpperCase() ||
        (limit !== undefined && (!Number.isInteger(limit) || limit < 0))
      )
        throw Error("Invalid table reference");
      const field = index(t, m[2]);
      let total = 0;
      for (let i = 0; i < Math.min(t.ids.length, limit ?? Infinity); i++) {
        const value = calc.read({
          sheetId: t.sheetId,
          row: t.row + 1 + i,
          column: t.column + field,
        });
        if (typeof value === "object") throw Error("Errored table cell");
        if (typeof value === "number") total += value;
      }
      if (!Number.isFinite(total)) throw Error("Sum overflow");
      return total;
    },
    /** Release the calculation observer. */
    dispose() {
      disposed = true;
      calc.dispose();
    },
  };
}

import { freeze, empty } from "./immutable.js";
import { coversCell, validArea } from "./geometry.js";
import { address } from "./index.js";
import { intersects } from "./layout.js";
import {
  ownWorkbook,
  sealWorkbook,
  sheetById,
  validCount,
  isLiteral,
  readStoredCell,
  type Workbook,
  type StoredCell,
} from "./workbook.js";
import type { WorksheetWindow } from "./worksheet.js";

/** A named rectangle including one header row. Optional product fills the last column. */
export type TableDefinition = WorksheetWindow &
  Readonly<{
    name: string;
    sheetId: string;
    product?: Readonly<{ field: string; left: string; right: string }>;
  }>;
/** A validated table binding. Row IDs are session-local and remain stable across view order and history. */
export type WorkbookTable = TableDefinition &
  Readonly<{ fields: readonly string[]; ids: readonly string[] }>;
export type Tables = readonly WorkbookTable[];
export function tableAt(
  book: Workbook,
  sheetId: string,
  { row, column }: import("./index.js").Cell,
) {
  return book.tables?.find((t) => coversCell(t, sheetId, row, column));
}

export function tableByName(book: Workbook, name: string) {
  const t = book.tables?.find(
    (x) => x.name.toUpperCase() === name.toUpperCase(),
  );
  if (!t) throw Error("Unknown table");
  return t;
}
function sheet(book: Workbook, id: string) {
  const s = sheetById(book, id);
  if (!s) throw Error("Unknown worksheet");
  return s;
}
function bounds(book: Workbook, d: TableDefinition) {
  if (
    !validArea(d) ||
    d.rows < 2 ||
    d.columns > 256 ||
    d.rows > 100001 ||
    d.rows * d.columns > 1000000
  )
    throw Error("Invalid table dimensions");
  if (
    book.tables?.some((t) => t.sheetId === d.sheetId && intersects(t, d)) ||
    book.layout?.some(
      (m) => m.kind === "merge" && m.sheetId === d.sheetId && intersects(m, d),
    )
  )
    throw Error("Overlapping table or merge");
}
export function productFormula(
  t: TableDefinition,
  fields: readonly string[],
  row: number,
) {
  const at = (name: string) =>
    address({ row, column: t.column + fields.indexOf(name) });
  return at(t.product!.left) + "*" + at(t.product!.right);
}
// Pass revision zero for imports and omit the binding for live edits. Restoring
// an existing binding requires all original IDs and validates each one.
export function define(
  book: Workbook,
  input: TableDefinition,
  binding?: WorkbookTable | 0,
) {
  const { name, sheetId, row, column, rows, columns, product } = input;
  const d = {
    name,
    sheetId,
    row,
    column,
    rows,
    columns,
    ...(product === undefined
      ? {}
      : {
          product: freeze({
            field: product.field,
            left: product.left,
            right: product.right,
          }),
        }),
  };
  const current = book.tables ?? empty;
  if (
    typeof name !== "string" ||
    !/^[a-z_][a-z0-9_]{0,62}$/i.test(name) ||
    /^(?:[a-z]{1,3}\d+|r\d*c\d*|[rc])$/i.test(name) ||
    current.length >= 32 ||
    current.some((t) => t.name.toUpperCase() === name.toUpperCase())
  )
    throw Error("Invalid or duplicate table name");
  bounds(book, d);
  const source = sheet(book, sheetId);
  const fields = freeze(
    Array.from({ length: columns }, (_, i) => {
      const field = readStoredCell(source, { row, column: column + i });
      if (
        typeof field !== "string" ||
        !field.trim() ||
        field !== field.trim() ||
        field.length > 128 ||
        /[[\]#@']/.test(field)
      )
        throw Error("Invalid table header");
      return field;
    }),
  );
  if (new Set(fields.map((f) => f.toUpperCase())).size !== columns)
    throw Error("Duplicate table header");
  const writes: (StoredCell & { sheetId: string })[] = [];
  if (d.product) {
    const { field, left, right } = d.product;
    if (
      fields.at(-1) !== field ||
      ![left, right].every((x) => x !== field && fields.includes(x))
    )
      throw Error("Invalid calculated column");
    for (let y = row + 1; y < row + rows; y++) {
      for (const field of [left, right])
        if (
          typeof readStoredCell(source, {
            row: y,
            column: column + fields.indexOf(field),
          }) !== "number"
        )
          throw Error("Expected a numeric product operand");
      const pos = { sheetId, row: y, column: column + columns - 1 };
      const value = readStoredCell(source, pos),
        formula = productFormula(d, fields, y);
      // Only a live edit may propose writes. Import and restoration must
      // find the exact product in the existing worksheet.
      if (value === undefined && binding === undefined)
        writes.push({ ...pos, value: freeze({ formula }) });
      else if (
        typeof value !== "object" ||
        !("formula" in value) ||
        value.formula !== formula
      )
        throw Error("Calculated column would overwrite data");
    }
  }
  const original = binding && binding.ids;
  if (binding && (!Array.isArray(original) || original.length !== rows - 1))
    throw Error("Invalid record IDs");
  const ids = Array.from({ length: rows - 1 }, (_, i) => {
    const at = row + 1 + i;
    if (!original) {
      const created = binding === 0 ? 0 : book.revision + 1;
      return name + ":" + created + ":" + at;
    }
    const id = original[i];
    if (typeof id !== "string" || id.length > 128)
      throw Error("Invalid record ID");
    const revision = Number(id.split(":")[1]);
    if (
      !validCount(revision, book.revision) ||
      id !== name + ":" + revision + ":" + at
    )
      throw Error("Invalid record ID");
    return id;
  });
  const table = freeze({ ...d, fields, ids: freeze(ids) });
  return { tables: freeze([...current, table]), writes };
}
/**
 * Add a validated table binding to a revision-zero workbook during import.
 * The returned snapshot shares the restored worksheet cells and keeps saved
 * results intact. Record IDs use the table name, revision zero and row index.
 *
 * Throws for later revisions, invalid definitions or a product column that
 * would need any cell writes. Keep the previous snapshot on failure. Use
 * WorkbookEditor.defineTable to make a live, undoable edit.
 * @example
 * ```ts
 * const bound = withImportedTable(snapshot, {
 *   name: "SalesData", sheetId: "sales",
 *   row: 0, column: 0, rows: 5, columns: 3
 * });
 * ```
 */
export function withImportedTable(
  snapshot: Workbook,
  definition: TableDefinition,
): Workbook {
  const book = ownWorkbook(snapshot);
  if (book.revision !== 0) throw Error("Imported tables require revision zero");
  const { tables } = define(book, definition, 0);
  return sealWorkbook({ ...book, tables });
}

export function restoreTables(book: Workbook, tables: Tables) {
  if (!Array.isArray(tables) || tables.length > 32)
    throw Error("Invalid table list");
  let result: Tables = empty;
  for (const t of tables)
    result = define({ ...book, tables: result }, t, t).tables;
  return result;
}
export function append(
  book: Workbook,
  name: string,
  values: readonly (string | boolean | number)[],
) {
  const t = tableByName(book, name),
    row = t.row + t.rows,
    source = sheet(book, t.sheetId);
  if (
    !Array.isArray(values) ||
    values.length !== t.columns - Number(!!t.product)
  )
    throw Error("Invalid record length");
  const next = freeze({
    ...t,
    rows: t.rows + 1,
    ids: freeze([...t.ids, t.name + ":" + (book.revision + 1) + ":" + row]),
  });
  bounds({ ...book, tables: book.tables!.filter((x) => x !== t) }, next);
  const writes = Array.from({ length: t.columns }, (_, i) => {
    const at = { sheetId: t.sheetId, row, column: t.column + i };
    if (readStoredCell(source, at) !== undefined)
      throw Error("Table would overwrite occupied cells");
    if (t.product && i === t.columns - 1)
      return {
        ...at,
        value: freeze({ formula: productFormula(t, t.fields, row) }),
      };
    const value = values[i];
    if (
      !isLiteral(value) ||
      (t.product &&
        [t.product.left, t.product.right].includes(t.fields[i]) &&
        typeof value !== "number")
    )
      throw Error("Invalid record value");
    return { ...at, value };
  });
  return {
    writes,
    tables: freeze(book.tables!.map((x) => (x === t ? next : x))),
  };
}

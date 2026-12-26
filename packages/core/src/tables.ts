import { address } from "./index.js";
import { intersects } from "./layout.js";
import { readStoredCell, type Workbook, type StoredCell } from "./workbook.js";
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
export const emptyTables: Tables = Object.freeze([]);
export function tableAt(
  book: Workbook,
  sheetId: string,
  { row, column }: import("./index.js").Cell,
) {
  return book.tables?.find(
    (t) =>
      t.sheetId === sheetId &&
      row >= t.row &&
      row < t.row + t.rows &&
      column >= t.column &&
      column < t.column + t.columns,
  );
}

export function tableByName(book: Workbook, name: string) {
  const t = book.tables?.find(
    (x) => x.name.toUpperCase() === name.toUpperCase(),
  );
  if (!t) throw Error("Unknown table");
  return t;
}
function sheet(book: Workbook, id: string) {
  const s = book.sheets.find((x) => x.id === id);
  if (!s) throw Error("Unknown worksheet");
  return s;
}
function bounds(book: Workbook, d: TableDefinition) {
  if (
    ![d.row, d.column, d.rows, d.columns].every(Number.isInteger) ||
    d.row < 0 ||
    d.column < 0 ||
    d.rows < 2 ||
    d.columns < 1 ||
    d.columns > 256 ||
    d.rows > 100001 ||
    d.row + d.rows > 1048576 ||
    d.column + d.columns > 16384 ||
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
export function define(
  book: Workbook,
  input: TableDefinition,
  restore?: WorkbookTable,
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
          product: Object.freeze({
            field: product.field,
            left: product.left,
            right: product.right,
          }),
        }),
  };
  const current = book.tables ?? emptyTables;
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
  const fields = Object.freeze(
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
      if (value === undefined && !restore)
        writes.push({ ...pos, value: Object.freeze({ formula }) });
      else if (
        typeof value !== "object" ||
        !("formula" in value) ||
        value.formula !== formula
      )
        throw Error("Calculated column would overwrite data");
    }
  }
  const original = restore?.ids;
  if (restore && (!Array.isArray(original) || original.length !== rows - 1))
    throw Error("Invalid record IDs");
  const ids = Array.from({ length: rows - 1 }, (_, i) => {
    const at = row + 1 + i;
    if (!original) return name + ":" + (book.revision + 1) + ":" + at;
    const id = original[i];
    if (typeof id !== "string" || id.length > 128)
      throw Error("Invalid record ID");
    const revision = Number(id.split(":")[1]);
    if (
      !Number.isSafeInteger(revision) ||
      revision < 0 ||
      revision > book.revision ||
      id !== name + ":" + revision + ":" + at
    )
      throw Error("Invalid record ID");
    return id;
  });
  const table = Object.freeze({ ...d, fields, ids: Object.freeze(ids) });
  return { tables: Object.freeze([...current, table]), writes };
}
export function restoreTables(book: Workbook, tables: Tables) {
  if (!Array.isArray(tables) || tables.length > 32)
    throw Error("Invalid table list");
  let result = emptyTables;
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
  const next = Object.freeze({
    ...t,
    rows: t.rows + 1,
    ids: Object.freeze([
      ...t.ids,
      t.name + ":" + (book.revision + 1) + ":" + row,
    ]),
  });
  bounds({ ...book, tables: book.tables!.filter((x) => x !== t) }, next);
  const writes = Array.from({ length: t.columns }, (_, i) => {
    const at = { sheetId: t.sheetId, row, column: t.column + i };
    if (readStoredCell(source, at) !== undefined)
      throw Error("Table would overwrite occupied cells");
    if (t.product && i === t.columns - 1)
      return {
        ...at,
        value: Object.freeze({ formula: productFormula(t, t.fields, row) }),
      };
    const value = values[i];
    if (
      !["string", "boolean", "number"].includes(typeof value) ||
      (typeof value === "number" && !Number.isFinite(value)) ||
      (t.product &&
        [t.product.left, t.product.right].includes(t.fields[i]) &&
        typeof value !== "number")
    )
      throw Error("Invalid record value");
    return { ...at, value };
  });
  return {
    writes,
    tables: Object.freeze(book.tables!.map((x) => (x === t ? next : x))),
  };
}

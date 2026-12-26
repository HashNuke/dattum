import { address, type WorkbookPresenter } from "./index.js";
import { parseEntryText } from "./entry-text.js";
import {
  append,
  define,
  tableByName,
  type TableDefinition,
  type WorkbookTable,
} from "./tables.js";
import {
  worksheetData,
  regionAddress,
  worksheetRegion,
} from "./worksheet-data.js";
import { readStoredCell, type Workbook, type Worksheet } from "./workbook.js";

/** A proposed definition on the active worksheet. Headers occupy the first row. */
export type WorksheetTableOptions = Readonly<{
  /** A local A1 rectangle, inclusive of headers and the optional product destination. */
  range: string;
  /** A workbook-unique identifier with up to 63 ASCII letters, digits and underscores. */
  name: string;
  /** Optional numeric fields whose same-row product fills the last column. */
  product?: Readonly<{ left: string; right: string }>;
}>;
/** A table field, inferred from homogeneous literals or the protected product. */
export type WorksheetTableField = Readonly<{
  name: string;
  type: "text" | "number" | "boolean" | "product";
}>;

function checkProduct(a: unknown, b: unknown, at: string) {
  if (typeof a !== "number" || typeof b !== "number" || !Number.isFinite(a * b))
    throw Error("Choose numeric inputs with a finite product for " + at + ".");
}

function inspectFields(sheet: Worksheet, table: WorkbookTable) {
  const { row, column, columns, rows, fields, product } = table;
  const types = fields.map((name, i): WorksheetTableField => {
    let type: WorksheetTableField["type"] | undefined;
    for (let r = row + 1; r < row + rows; r++) {
      const at = { row: r, column: column + i };
      const value = readStoredCell(sheet, at);
      if (product && i === columns - 1) {
        // defineTable also checks the exact A1 expression at commit time.
        if (
          value !== undefined &&
          (typeof value !== "object" ||
            !("formula" in value) ||
            value.cached !== undefined)
        )
          throw Error(
            "Use an empty cell or the exact uncached product in " +
              address(at) +
              ".",
          );
        const operand = (key: string) =>
          readStoredCell(sheet, {
            row: r,
            column: column + fields.indexOf(key),
          });
        checkProduct(
          operand(product.left),
          operand(product.right),
          address(at),
        );
        type = "product";
        continue;
      }
      if (
        value === undefined ||
        typeof value === "object" ||
        (typeof value === "string" && !value.trim())
      )
        throw Error(
          "Enter a literal value for " + name + " in " + address(at) + ".",
        );
      const next =
        typeof value === "number"
          ? "number"
          : typeof value === "boolean"
            ? "boolean"
            : "text";
      if (type && type !== next)
        throw Error("Mixed types in " + name + " at " + address(at) + ".");
      type = next;
    }
    return Object.freeze({ name, type: type! });
  });
  return Object.freeze(types);
}
function details(sheet: Worksheet, table: WorkbookTable) {
  return {
    name: table.name,
    sheet: sheet.name,
    range: regionAddress(table),
    records: table.rows - 1,
    labels: table.fields,
    product: table.product,
  };
}
function appendBlock(book: Workbook, sheet: Worksheet, table: WorkbookTable) {
  const { row, column, rows, columns, fields, name } = table;
  if (rows >= 100001 || row + rows >= 1048576 || (rows + 1) * columns > 1000000)
    return "Another row would exceed the table or worksheet limits.";
  for (let i = 0; i < columns; i++) {
    const at = { row: row + rows, column: column + i };
    if (readStoredCell(sheet, at) !== undefined)
      return address(at) + " is occupied. Choose a table with space below it.";
  }
  // Ask the same transaction planner about collisions with merges or other tables.
  try {
    append(
      book,
      name,
      fields.slice(0, columns - Number(!!table.product)).map(() => 1),
    );
  } catch (e) {
    return e instanceof Error ? e.message : "Cannot expand this table.";
  }
}
function record(
  table: WorkbookTable,
  fields: readonly WorksheetTableField[],
  input: readonly string[],
) {
  const size = table.columns - Number(!!table.product);
  if (!Array.isArray(input) || input.length !== size)
    throw Error("Enter one value per input field.");
  const values = Array.from({ length: size }, (_, i) => {
    const { name, type } = fields[i];
    const raw = input[i];
    if (typeof raw !== "string" || !raw.trim())
      throw Error("Enter a value for " + name + ".");
    if (type === "text") return raw;
    const value = parseEntryText(raw.trim());
    if (typeof value !== type || value === undefined)
      throw Error(
        "Enter " +
          (type === "number" ? "a number" : "true or false") +
          " for " +
          name +
          ".",
      );
    return value;
  });
  const product = table.product;
  if (product)
    checkProduct(
      values[table.fields.indexOf(product.left)],
      values[table.fields.indexOf(product.right)],
      product.field,
    );
  return values;
}

/**
 * Create a named table or append a typed record in a trusted, authored worksheet.
 * Use a presenter with formula entry. A review is bound to the exact presenter
 * snapshot. Selection, mode, workbook and sheet changes expire pending actions.
 * All edits and table metadata go through the editor's undoable transactions.
 * @throws Error if the presenter is untrusted or editing. Invalid definitions,
 * mixed or missing data and occupied append targets fail without changing cells.
 * @example
 * ```ts
 * const tables = createWorksheetTables(presenter);
 * const plan = tables.review({
 *   name:"Orders", range:"A1:D5", product:{left:"Units", right:"Price"}
 * });
 * plan.create();
 * const next = tables.inspect("Orders");
 * if (!next.blocked) next.append(["Tea","2","4.5"]);
 * tables.dispose();
 * ```
 */
export function createWorksheetTables(presenter: WorkbookPresenter) {
  const data = worksheetData(presenter);
  return Object.freeze({
    /** Return the active sheet's table names in definition order. */
    names() {
      const { state, sheet } = data.bind();
      return Object.freeze(
        (state.book.tables ?? [])
          .filter((t) => t.sheetId === sheet.id)
          .map((t) => t.name),
      );
    },
    /** Read literal, unique column labels for a proposed range, without writing. */
    headers(range: string) {
      const { state, sheet } = data.bind();
      return worksheetRegion(state, sheet, range).labels;
    },
    /** Inspect types and planned formulas. No cells change until create succeeds. */
    review(input: WorksheetTableOptions) {
      const { state, sheet } = data.bind();
      const { range, name, product } = input;
      if (typeof name !== "string" || /_x[\da-f]{4}_/i.test(name))
        throw Error("Invalid table name");
      const { area, labels } = worksheetRegion(state, sheet, range);
      const spec: TableDefinition = {
        ...area,
        name,
        sheetId: sheet.id,
        ...(product === undefined
          ? {}
          : {
              product: {
                field: labels.at(-1)!,
                left: product.left,
                right: product.right,
              },
            }),
      };
      const { tables, writes } = define(state.book, spec);
      const definition = tables.at(-1)!;
      const info = details(sheet, definition);
      const fields = inspectFields(sheet, definition);
      data.current(state);
      return Object.freeze({
        ...info,
        fields,
        /** Number of blank product cells which will receive a formula. */
        fill: writes.length,
        /** Create the reviewed definition and calculated values as one undo step. */
        create: () =>
          data.commit(state, () =>
            data.editor.defineTable(state.revision, spec),
          ),
      });
    },
    /** Inspect a current table by name. Check blocked before offering append. */
    inspect(name: string) {
      const { state, sheet } = data.bind();
      const table = tableByName(state.book, name);
      if (sheet.id !== table.sheetId)
        throw Error("Choose a table on the active worksheet.");
      const info = details(sheet, table);
      // A host can clear an input after creation. Retain the physical range
      // and headers so it is still possible to locate and repair the source.
      let fields: readonly WorksheetTableField[] = Object.freeze([]);
      let blocked: string | undefined;
      try {
        fields = inspectFields(sheet, table);
        blocked = appendBlock(state.book, sheet, table);
      } catch (error) {
        blocked =
          error instanceof Error ? error.message : "Invalid table data.";
      }
      const row = table.row + table.rows;
      return Object.freeze({
        ...info,
        /** Next record address when the worksheet has room. */
        target:
          row < 1048576 ? regionAddress({ ...table, row, rows: 1 }) : undefined,
        /** Why appending a record would be unsafe. Undefined when space is available. */
        blocked,
        /** Input types and product field. Empty while an existing entry requires repair. */
        fields,
        /** Highlight the complete physical range, including the header. */
        select: () => data.select(state, table),
        /** Append in field order, omitting the product. Numeric inputs are raw
         * decimals and booleans accept true or false. Text remains literal. */
        append(input: readonly string[]) {
          data.current(state);
          if (blocked) throw Error(blocked);
          const values = record(table, fields, input);
          return data.commit(state, () =>
            data.editor.appendTable(state.revision, table.name, values),
          );
        },
      });
    },
    /** Expire pending actions. Leaves the workbook and presenter available. */
    dispose: data.dispose,
  });
}
/** A controller bound to one authored presenter. */
export type WorksheetTables = ReturnType<typeof createWorksheetTables>;

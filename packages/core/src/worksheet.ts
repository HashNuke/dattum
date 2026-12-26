import { address, columnName, type Cell } from "./index.js";
import {
  readStoredCell,
  type Scalar,
  type StoredValue,
  type Workbook,
} from "./workbook.js";

/** Zero-based visible origin and requested size. At most 10,000 cells per projection. */
export type WorksheetWindow = Cell &
  Readonly<{ rows: number; columns: number }>;

function display(value?: Scalar) {
  if (value === undefined) return "";
  if (typeof value === "object") return value.error;
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  return String(value);
}
function describe(value?: StoredValue) {
  const base = { source: "", cached: false };
  if (value === undefined) return { ...base, kind: "blank", text: "" };
  if (typeof value === "object" && "formula" in value)
    return {
      kind: "formula",
      source: "=" + value.formula,
      cached: value.cached !== undefined,
      text:
        value.cached === undefined
          ? "=" + value.formula
          : display(value.cached),
    };
  return {
    ...base,
    kind:
      typeof value === "object"
        ? "error"
        : typeof value === "string"
          ? "text"
          : typeof value,
    text: display(value),
  };
}

/**
 * Present a bounded worksheet window independently of the selected cell.
 * Selection may be off screen. Cached formula results are unverified.
 * @throws RangeError for an unknown sheet, invalid position or oversized request.
 */
export function projectWorksheet(
  book: Workbook,
  sheetId: string,
  selection: Cell,
  window: WorksheetWindow,
) {
  const sheet = book.sheets.find((s) => s.id === sheetId);
  if (!sheet) throw new RangeError("Unknown worksheet");
  if (
    ![window.rows, window.columns].every((n) => Number.isInteger(n) && n > 0) ||
    window.rows * window.columns > 10000
  )
    throw new RangeError("Invalid worksheet window");
  readStoredCell(sheet, window);
  const inspector = {
    address: address(selection),
    ...describe(readStoredCell(sheet, selection)),
  };
  const headers = Array.from(
    { length: Math.min(window.columns, 16384 - window.column) },
    (_, i) => columnName(window.column + i),
  );
  const rows = Array.from(
    { length: Math.min(window.rows, 1048576 - window.row) },
    (_, i) => {
      const row = window.row + i;
      return {
        row,
        cells: headers.map((_, j) => {
          const column = window.column + j;
          return {
            row,
            column,
            selected: row === selection.row && column === selection.column,
            text: describe(readStoredCell(sheet, { row, column })).text,
          };
        }),
      };
    },
  );
  return { name: sheet.name, inspector, headers, rows };
}

/** Projected headers, display cells and selected cell details for one view. */
export type WorksheetView = ReturnType<typeof projectWorksheet>;

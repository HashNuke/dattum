import { checkCode, formatNumber, type NumberFormatCode } from "./numbers.js";
import type { Workbook } from "./workbook.js";
import type { Insertion } from "./structural.js";
import type { WorksheetWindow } from "./worksheet.js";
import type { Cell } from "./index.js";

/** A shared numeric style over a zero-based rectangle, including blank cells. Later patches win. */
export type FormatRange = WorksheetWindow &
  Readonly<{ sheetId: string; code: NumberFormatCode }>;
export type Formats = readonly FormatRange[];
export const emptyFormats: Formats = Object.freeze([]);
function contains(a: FormatRange, b: WorksheetWindow & { sheetId: string }) {
  return (
    a.sheetId === b.sheetId &&
    a.row <= b.row &&
    a.column <= b.column &&
    a.row + a.rows >= b.row + b.rows &&
    a.column + a.columns >= b.column + b.columns
  );
}
/** Resolve the last stored format for this worksheet position. Unstyled cells use General. */
export function numberFormatAt(
  book: Workbook,
  at: Cell & { sheetId: string },
): NumberFormatCode {
  const point = { ...at, rows: 1, columns: 1 };
  const ranges = book.formats ?? emptyFormats;
  for (let i = ranges.length - 1; i >= 0; i--)
    if (contains(ranges[i], point)) return ranges[i].code;
  return "General";
}
export function numericText(
  book: Workbook,
  at: Cell & { sheetId: string },
  value: unknown,
  fallback: string,
  locale?: string,
) {
  if (typeof value !== "number" || !book.formats?.length) return fallback;
  return formatNumber(value, numberFormatAt(book, at), {
    dateSystem: book.dateSystem,
    locale,
  });
}
export function patchFormats(book: Workbook, patch: Formats): Formats {
  if (!Array.isArray(patch) || patch.length > 1024)
    throw RangeError("Invalid format batch");
  let result = [...(book.formats ?? [])];
  for (let i = 0, length = patch.length; i < length; i++) {
    const { sheetId, row, column, rows, columns, code } = patch[i];
    checkCode(code);
    if (
      !book.sheets.some((s) => s.id === sheetId) ||
      ![row, column, rows, columns].every(Number.isInteger) ||
      row < 0 ||
      column < 0 ||
      rows < 1 ||
      columns < 1 ||
      row + rows > 1048576 ||
      column + columns > 16384
    )
      throw RangeError("Invalid format area");
    const range = Object.freeze({ sheetId, row, column, rows, columns, code });
    const overlaps = (r: FormatRange) =>
      r.sheetId === sheetId &&
      r.row < row + rows &&
      row < r.row + r.rows &&
      r.column < column + columns &&
      column < r.column + r.columns;
    let last = result.length - 1;
    while (last >= 0 && !overlaps(result[last])) last--;
    if (
      last >= 0 &&
      contains(result[last], range) &&
      result[last].code === code
    )
      continue;
    result = result.filter((r) => !contains(range, r));
    if (code !== "General" || result.some(overlaps)) result.push(range);
  }
  if (result.length > 1024) throw RangeError("Too many format ranges");
  return Object.freeze(result);
}
export function insertFormats(
  book: Workbook,
  request: Insertion,
  restricted: boolean,
) {
  const { axis, before, sheetId } = request,
    size = axis === "row" ? "rows" : "columns";
  const result = (book.formats ?? []).map((r) => {
    if (r.sheetId !== sheetId || before >= r[axis] + r[size]) return r;
    // Cell policies cannot authorize a whole unpopulated rectangle.
    if (restricted) throw Error("Protected format range");
    const key = before <= r[axis] ? axis : size;
    return { ...r, [key]: r[key] + 1 };
  });
  if (result.every((r, i) => book.formats?.[i] === r)) return;
  return patchFormats({ ...book, formats: undefined }, result);
}

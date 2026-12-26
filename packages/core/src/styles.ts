import { intersects } from "./layout.js";
import { internAppearance, type CellAppearance } from "./appearance.js";
import { checkCode, formatNumber, type NumberFormatCode } from "./numbers.js";
import type { Workbook } from "./workbook.js";
import type { Insertion } from "./structural.js";
import type { WorksheetWindow } from "./worksheet.js";
import type { Cell } from "./index.js";

/** A zero-based rectangle including blank cells. Number and visual layers are independent. Later patches win within each layer. Pass null to clear appearance. */
export type FormatRange = WorksheetWindow &
  Readonly<
    { sheetId: string } & (
      | { code: NumberFormatCode; appearance?: never }
      | { appearance: CellAppearance | null; code?: never }
    )
  >;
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
    if (ranges[i].code !== undefined && contains(ranges[i], point))
      return ranges[i].code!;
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
  const pool = new Map<string, CellAppearance>();
  for (const r of result)
    if (r.appearance) pool.set(JSON.stringify(r.appearance), r.appearance);
  for (let i = 0, length = patch.length; i < length; i++) {
    const { sheetId, row, column, rows, columns, code, appearance } = patch[i];
    if (appearance === undefined) checkCode(code);
    else if (code !== undefined) throw Error("Ambiguous format");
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
    const base = { sheetId, row, column, rows, columns };
    const range: FormatRange = Object.freeze(
      appearance === undefined
        ? { ...base, code }
        : { ...base, appearance: internAppearance(appearance, pool) },
    );
    if (
      book.layout?.some(
        (m) =>
          m.kind === "merge" &&
          m.sheetId === sheetId &&
          intersects(m, range) &&
          !contains(range, m),
      )
    )
      throw Error("Cannot split a merged cell");
    const layer = (r: FormatRange) =>
      (r.code === undefined) === (code === undefined);
    const overlaps = (r: FormatRange) =>
      layer(r) &&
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
      result[last].code === code &&
      result[last].appearance === range.appearance
    )
      continue;
    result = result.filter((r) => !layer(r) || !contains(range, r));
    if ((code !== "General" && appearance !== null) || result.some(overlaps))
      result.push(range);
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
    // A column default covers every row, including the newly inserted one.
    // Growing it or shifting its top would exceed the worksheet bounds.
    if (axis === "row" && r.row === 0 && r.rows === 1048576) return r;
    // Cell policies cannot authorize a whole unpopulated rectangle.
    if (restricted) throw Error("Protected format range");
    const key = before <= r[axis] ? axis : size;
    return { ...r, [key]: r[key] + 1 };
  });
  if (result.every((r, i) => book.formats?.[i] === r)) return;
  return patchFormats(
    { ...book, formats: undefined, layout: undefined },
    result,
  );
}

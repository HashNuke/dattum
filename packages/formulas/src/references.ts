import { columnName, type Cell } from "./values.js";
import {
  parseFormula,
  type FormulaReference,
  type ReferencePoint,
} from "./expression.js";

/** A source coordinate qualified by the stable worksheet ID. */
export type FormulaCell = Cell & Readonly<{ sheetId: string }>;
/** A sheet-qualified inclusive rectangle in zero-based coordinates. */
export type Area = {
  sheetId: string;
  top: number;
  left: number;
  bottom: number;
  right: number;
};
/** Resolve an A1 reference using worksheet names and the calling sheet's stable ID.
 * Return undefined if the named sheet is absent. Whole axes stay a single rectangle.
 */
export function resolve(
  book: {
    readonly sheets: readonly { readonly name: string; readonly id: string }[];
  },
  sheetId: string,
  ref: FormulaReference,
): Area | undefined {
  const target =
    ref.sheet === undefined
      ? sheetId
      : book.sheets.find(
          (s) => s.name.toUpperCase() === ref.sheet!.toUpperCase(),
        )?.id;
  if (target === undefined) return;
  const { first: a, last: b = a } = ref;
  return {
    sheetId: target,
    top: Math.min(a.row ?? 0, b.row ?? 0),
    bottom: Math.max(a.row ?? 1048575, b.row ?? 1048575),
    left: Math.min(a.column ?? 0, b.column ?? 0),
    right: Math.max(a.column ?? 16383, b.column ?? 16383),
  };
}
export function printPoint(p: ReferencePoint) {
  const { row, column } = p;
  if (
    (row !== undefined &&
      (!Number.isInteger(row) || row < 0 || row >= 1048576)) ||
    (column !== undefined &&
      (!Number.isInteger(column) || column < 0 || column >= 16384))
  )
    throw RangeError("Reference outside worksheet");
  return (
    (column === undefined
      ? ""
      : (p.fixedColumn ? "$" : "") + columnName(column)) +
    (row === undefined ? "" : (p.fixedRow ? "$" : "") + (row + 1))
  );
}
/** Rewrite a parsed occurrence while retaining its original sheet qualifier.
 * Returns just the replacement text. Out-of-bounds endpoints throw RangeError.
 */
export function transformReference(
  source: string,
  r: FormulaReference,
  move: (p: ReferencePoint) => ReferencePoint,
) {
  const text = source.slice(r.start, r.end);
  const prefix = text.slice(0, text.lastIndexOf("!") + 1);
  return (
    prefix +
    printPoint(move(r.first)) +
    (r.last ? ":" + printPoint(move(r.last)) : "")
  );
}
/** Copy supported source by a relative displacement. Preserve fixed axes and literal text.
 * Reject any copy that would move an endpoint outside the grid.
 */
export function copyFormula(source: string, delta: Cell) {
  const parsed = parseFormula(source);
  if (parsed.problem) throw Error("Unsupported source");
  function move(p: ReferencePoint) {
    return {
      ...p,
      row: p.row === undefined || p.fixedRow ? p.row : p.row + delta.row,
      column:
        p.column === undefined || p.fixedColumn
          ? p.column
          : p.column + delta.column,
    };
  }
  let result = source;
  for (const r of parsed.references.slice().reverse())
    result =
      result.slice(0, r.start) +
      transformReference(source, r, move) +
      result.slice(r.end);
  return result;
}

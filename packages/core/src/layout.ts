import { readStoredCell, type Workbook } from "./workbook.js";
import type { Cell } from "./index.js";
import type { WorksheetWindow } from "./worksheet.js";
import type { Insertion } from "./structural.js";
type Position = Cell & { sheetId: string };
/** One rectangular merged area. The top-left cell owns the value. */
export type Merge = WorksheetWindow &
  Readonly<{ kind: "merge"; sheetId: string }>;
/** A stored width in CSS pixels. */
export type ColumnWidth = Readonly<{
  kind: "width";
  sheetId: string;
  column: number;
  pixels: number;
}>;
/** Immutable stored merges and column widths. */
export type Layout = readonly (Merge | ColumnWidth)[];
/** Unmerge at any covered position. Pass null pixels to reset a width. */
export type LayoutEdit =
  | Merge
  | Readonly<Position & { kind: "unmerge" }>
  | Readonly<Omit<ColumnWidth, "pixels"> & { pixels: number | null }>;
export const emptyLayout: Layout = Object.freeze([]);
/** Find the area containing a position, including its anchor. */
export function mergeAt(book: Workbook, at: Position): Merge | undefined {
  return book.layout?.find(
    (r): r is Merge =>
      r.kind === "merge" &&
      r.sheetId === at.sheetId &&
      at.row >= r.row &&
      at.row < r.row + r.rows &&
      at.column >= r.column &&
      at.column < r.column + r.columns,
  );
}
/** Resolve the stored width. A host may override it for one view. */
export function columnWidthAt(book: Workbook, sheetId: string, column: number) {
  return book.layout?.find(
    (r): r is ColumnWidth =>
      r.kind === "width" && r.sheetId === sheetId && r.column === column,
  )?.pixels;
}
export function intersects(a: WorksheetWindow, b: WorksheetWindow) {
  return (
    a.row < b.row + b.rows &&
    b.row < a.row + a.rows &&
    a.column < b.column + b.columns &&
    b.column < a.column + a.columns
  );
}
export function patchLayout(
  book: Workbook,
  edits: readonly LayoutEdit[],
  restore = false,
): Layout {
  if (!Array.isArray(edits) || edits.length > 256)
    throw Error("Invalid layout batch");
  const result = [...(book.layout ?? [])];
  let visits = 0;
  for (let i = 0, length = edits.length; i < length; i++) {
    const edit: LayoutEdit = edits[i],
      { kind, sheetId, column } = edit;
    const sheet = book.sheets.find((s) => s.id === sheetId);
    if (!sheet || !Number.isInteger(column) || column < 0 || column >= 16384)
      throw Error("Invalid layout position");
    if (kind === "width") {
      const { pixels } = edit;
      const previous = result.findIndex(
        (r) =>
          r.kind === "width" && r.sheetId === sheetId && r.column === column,
      );
      if (pixels === null && !restore) {
        if (previous >= 0) result.splice(previous, 1);
        continue;
      }
      if (
        pixels === null ||
        !Number.isInteger(pixels) ||
        pixels < 48 ||
        pixels > 640
      )
        throw Error("Invalid column width");
      if (restore && previous >= 0) throw Error("Duplicate column width");
      result[previous < 0 ? result.length : previous] = Object.freeze({
        kind,
        sheetId,
        column,
        pixels,
      });
      continue;
    }
    const { row } = edit;
    readStoredCell(sheet, { row, column });
    if (kind === "unmerge" && !restore) {
      const merge = mergeAt(
        { ...book, layout: result },
        { sheetId, row, column },
      );
      if (!merge) throw Error("No merged cell here");
      result.splice(result.indexOf(merge), 1);
      continue;
    }
    if (kind !== "merge") throw Error("Unknown layout operation");
    const { rows, columns } = edit;
    if (
      !Number.isInteger(rows) ||
      !Number.isInteger(columns) ||
      rows < 1 ||
      columns < 1 ||
      rows * columns < 2 ||
      rows > 256 ||
      columns > 256 ||
      (visits += rows * columns) > 100000
    )
      throw Error("Invalid merge dimensions or batch limit");
    const area = Object.freeze({ kind, sheetId, row, column, rows, columns });
    if (
      result.some(
        (r) =>
          r.kind === "merge" && r.sheetId === sheetId && intersects(area, r),
      )
    )
      throw Error("Overlapping merge");
    for (let y = row; y < row + rows; y++)
      for (let x = column; x < column + columns; x++)
        if (
          (y !== row || x !== column) &&
          readStoredCell(sheet, { row: y, column: x }) !== undefined
        )
          throw Error("Merge would discard data");
    result.push(area);
  }
  if (
    result.length > 256 ||
    result.reduce(
      (n, r) => n + (r.kind === "merge" ? r.rows * r.columns : 0),
      0,
    ) > 100000
  )
    throw Error("Layout limit exceeded");
  // Independent layout edits commute. Canonical order keeps restored geometry clean.
  result.sort((a, b) =>
    a.sheetId !== b.sheetId
      ? a.sheetId < b.sheetId
        ? -1
        : 1
      : a.column - b.column ||
        (a.kind === "merge" ? a.row : -1) - (b.kind === "merge" ? b.row : -1),
  );
  return Object.freeze(result);
}
export function insertLayout(
  book: Workbook,
  request: Insertion,
  restricted: boolean,
) {
  if (!book.layout?.length) return;
  const { sheetId, axis, before } = request;
  const next = book.layout.map((r) => {
    if (r.sheetId !== sheetId || (r.kind === "width" && axis === "row"))
      return r;
    const start = axis === "column" ? r.column : r.kind === "merge" ? r.row : 0;
    if (before > start) {
      if (
        r.kind === "merge" &&
        before < start + (axis === "column" ? r.columns : r.rows)
      )
        throw Error("Insertion splits a merge");
      return r;
    }
    if (restricted) throw Error("Protected layout");
    const length =
      r.kind === "width" ? 1 : axis === "column" ? r.columns : r.rows;
    if (start + length >= (axis === "column" ? 16384 : 1048576))
      throw Error("Layout overflow");
    return Object.freeze({ ...r, [axis]: start + 1 });
  });
  return next.every((r, i) => book.layout![i] === r)
    ? undefined
    : Object.freeze(next);
}

// Expanding to include one merge may intersect another. Every additional
// pass includes at least one of the bounded set of merges in full.
export function expandRange(
  book: Workbook,
  sheetId: string,
  range: WorksheetWindow,
) {
  if (!book.layout?.length) return range;
  let changed = true;
  while (changed) {
    changed = false;
    for (const m of book.layout) {
      if (m.kind !== "merge" || m.sheetId !== sheetId || !intersects(range, m))
        continue;
      const row = Math.min(m.row, range.row),
        column = Math.min(m.column, range.column);
      const rows = Math.max(m.row + m.rows, range.row + range.rows) - row,
        columns =
          Math.max(m.column + m.columns, range.column + range.columns) - column;
      if (rows === range.rows && columns === range.columns) continue;
      range = Object.freeze({ row, column, rows, columns });
      changed = true;
    }
  }
  return range;
}

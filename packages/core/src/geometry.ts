import type { Cell } from "./index.js";
import type { WorksheetWindow } from "./worksheet.js";

// Only validate captured coordinates here. Callers still enforce sheet
// membership and their own limits on cells visited or stored.
export function validArea({ row, column, rows, columns }: WorksheetWindow) {
  return (
    [row, column, rows, columns].every(Number.isInteger) &&
    row >= 0 &&
    column >= 0 &&
    rows > 0 &&
    columns > 0 &&
    row + rows <= 1048576 &&
    column + columns <= 16384
  );
}

// Half-open bounds are shared by all stored worksheet layers. This avoids
// constructing one-cell rectangles while projecting the visible window.
export function coversCell(
  area: WorksheetWindow & { sheetId: string },
  sheetId: string,
  row: number,
  column: number,
) {
  return (
    area.sheetId === sheetId &&
    row >= area.row &&
    row < area.row + area.rows &&
    column >= area.column &&
    column < area.column + area.columns
  );
}

// The two rectangles must already belong to the same sheet.
export function coversArea(a: WorksheetWindow, b: WorksheetWindow) {
  return (
    a.row <= b.row &&
    a.column <= b.column &&
    a.row + a.rows >= b.row + b.rows &&
    a.column + a.columns >= b.column + b.columns
  );
}

export function sameCell(a: Cell, b: Cell) {
  return a.row === b.row && a.column === b.column;
}

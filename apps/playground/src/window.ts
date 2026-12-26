import { createAxis, type Axis } from "@dattam/dom";
import type { Cell } from "@dattam/core";

/** Physical layout for the workbook demo. All dimensions include column and row headers. */
export type Bounds = {
  heights?: Axis;
  widths?: Axis;
  rows: number;
  columns: number;
  width: number;
  height: number;
};
const rowHeight = 36,
  columnWidth = 150;
export const gutter = 84;
const clamp = (value: number, max: number) => Math.max(0, Math.min(value, max));
function metrics(size: Bounds) {
  const heights = size.heights ?? createAxis(rowHeight, size.rows);
  const widths = size.widths ?? createAxis(columnWidth, size.columns);
  const pixels = heights.offset(size.rows) + rowHeight;
  // Use compressed scroll coordinates above layout engine element size limits.
  const height = Math.min(16000000, pixels);
  const width = gutter + widths.offset(size.columns);
  const maxY = Math.max(0, height - size.height);
  return {
    width,
    heights,
    widths,
    height,
    maxY,
    maxX: Math.max(0, width - size.width),
    scale: maxY ? (pixels - size.height) / maxY : 1,
  };
}
export function jumpTo(size: Bounds, cell: Cell) {
  const { maxX, maxY, scale, heights, widths } = metrics(size);
  return {
    left: clamp(widths.offset(cell.column), maxX),
    top: clamp(Math.round(heights.offset(cell.row) / scale), maxY),
  };
}
export function windowAt(size: Bounds, x: number, y: number) {
  const { width, height, maxX, maxY, scale, heights, widths } = metrics(size);
  const scroll = clamp(y, maxY);
  const virtual = scroll * scale;
  const row = Math.max(0, heights.index(virtual) - 3);
  const column = Math.max(0, widths.index(clamp(x, maxX)) - 2);
  const rows = Math.min(
    size.rows - row,
    size.heights
      ? heights.index(virtual + size.height - 1) - heights.index(virtual) + 7
      : Math.ceil(size.height / rowHeight) + 7,
  );
  const columns = Math.min(
    size.columns - column,
    size.widths
      ? widths.index(clamp(x, maxX) + size.width - 1) -
          widths.index(clamp(x, maxX)) +
          5
      : Math.ceil(size.width / columnWidth) + 5,
  );
  const top = scroll + heights.offset(row) - virtual;
  return {
    width,
    height,
    top,
    left: widths.offset(column),
    tableWidth:
      gutter + widths.offset(column + columns) - widths.offset(column),
    window: { row, column, rows, columns },
  };
}

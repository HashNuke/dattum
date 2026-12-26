import type { Cell } from "@dattam/core";

/** Physical layout for the workbook demo. All dimensions include column and row headers. */
export type Bounds = {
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
  const pixels = (size.rows + 1) * rowHeight;
  // Use compressed scroll coordinates above layout engine element size limits.
  const height = Math.min(16000000, pixels);
  const width = gutter + size.columns * columnWidth;
  const maxY = Math.max(0, height - size.height);
  return {
    width,
    height,
    maxY,
    maxX: Math.max(0, width - size.width),
    scale: maxY ? (pixels - size.height) / maxY : 1,
  };
}
export function jumpTo(size: Bounds, cell: Cell) {
  const { maxX, maxY, scale } = metrics(size);
  return {
    left: clamp(cell.column * columnWidth, maxX),
    top: clamp(Math.round((cell.row * rowHeight) / scale), maxY),
  };
}
export function windowAt(size: Bounds, x: number, y: number) {
  const { width, height, maxX, maxY, scale } = metrics(size);
  const scroll = clamp(y, maxY);
  const virtual = scroll * scale;
  const row = Math.max(0, Math.floor(virtual / rowHeight) - 3);
  const column = Math.max(0, Math.floor(clamp(x, maxX) / columnWidth) - 2);
  const rows = Math.min(
    size.rows - row,
    Math.ceil(size.height / rowHeight) + 7,
  );
  const columns = Math.min(
    size.columns - column,
    Math.ceil(size.width / columnWidth) + 5,
  );
  const top = scroll + row * rowHeight - virtual;
  return {
    width,
    height,
    top,
    left: column * columnWidth,
    tableWidth: gutter + columns * columnWidth,
    window: { row, column, rows, columns },
  };
}

import { useLayoutEffect, useRef, useState, type RefObject } from "react";
import { bindGridResize, createAxis, type Axis } from "@dattam/dom";
import { columnName, type Cell } from "@dattam/core";

type Dimensions = {
  heights: Axis;
  widths: Axis;
  rowHeight: number;
  columnWidth: number;
  minGutter: number;
  /** Largest scrollable area visited in this session on this sheet. */
  rows: number;
  columns: number;
};
const sessions = new WeakMap<object, Map<string, Dimensions>>();
export function dimensions(owner: object, sheet: string, compact = false) {
  const sheets = sessions.get(owner) ?? new Map<string, Dimensions>();
  sessions.set(owner, sheets);
  const saved = sheets.get(sheet);
  if (saved) return saved;
  // Choose the base dimensions once per sheet. Pixel offsets and user
  // overrides must survive changes of viewport and remounts together.
  const touch =
    compact &&
    window.matchMedia?.("(max-width: 540px), (pointer: coarse)").matches;
  const rowHeight = compact ? (touch ? 28 : 24) : 36;
  const columnWidth = compact ? (touch ? 96 : 108) : 150;
  const axes = {
    rowHeight,
    columnWidth,
    minGutter: compact ? (touch ? 44 : 36) : 84,
    rows: compact ? 80 : 100,
    columns: 26,
    heights: createAxis(rowHeight, 1048576),
    widths: createAxis(columnWidth, 16384),
  };
  sheets.set(sheet, axes);
  return axes;
}

export function useResizeHandles(
  viewport: RefObject<HTMLDivElement | null>,
  axes: Dimensions,
  origin: Cell,
) {
  const [, invalidate] = useState(0);
  const controller = useRef<ReturnType<typeof bindGridResize> | null>(null);
  useLayoutEffect(() => {
    const binding = bindGridResize(viewport.current!.querySelector("table")!);
    controller.current = binding;
    return () => binding.dispose();
  }, [viewport, axes]);
  useLayoutEffect(() => {
    const grid = viewport.current!.querySelector("table")!;
    function attach(
      th: HTMLTableCellElement,
      axis: "row" | "column",
      index: number,
    ) {
      const rows = axis === "row";
      const sizes = rows ? axes.heights : axes.widths;
      const original = sizes.size(index);
      controller.current!.handle(th, {
        axis,
        label: rows ? String(index + 1) : columnName(index),
        size: original,
        preview(size) {
          sizes.set(index, size ?? original);
          invalidate((n) => n + 1);
        },
        set(size) {
          sizes.set(index, size ?? (rows ? axes.rowHeight : axes.columnWidth));
          invalidate((n) => n + 1);
        },
      });
    }
    Array.from(grid.tHead!.rows[0].cells)
      .slice(1)
      .forEach((th, i) => attach(th, "column", origin.column + i));
    Array.from(grid.tBodies[0].rows).forEach((tr, i) =>
      attach(tr.cells[0], "row", origin.row + i),
    );
  });
}

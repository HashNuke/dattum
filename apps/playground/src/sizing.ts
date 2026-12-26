import { useLayoutEffect, useRef, useState, type RefObject } from "react";
import { bindGridResize, createAxis, type Axis } from "@dattam/dom";
import { columnName, type Cell } from "@dattam/core";

type Dimensions = { heights: Axis; widths: Axis };
const sessions = new WeakMap<object, Map<string, Dimensions>>();
export function dimensions(owner: object, sheet: string) {
  const sheets = sessions.get(owner) ?? new Map<string, Dimensions>();
  sessions.set(owner, sheets);
  const saved = sheets.get(sheet);
  if (saved) return saved;
  const axes = {
    heights: createAxis(36, 1048576),
    widths: createAxis(150, 16384),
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
          sizes.set(index, size ?? (rows ? 36 : 150));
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

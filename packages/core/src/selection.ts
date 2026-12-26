import type { Cell } from "./index.js";

/** A view selection. Sorted records can occupy several separate runs. */
export type SelectionBand = Readonly<{
  anchor: Cell;
  extent: Cell;
  count: number;
  top: number;
  disjoint: boolean;
  /** Whether a view row belongs to the selected set. */
  hasRow: (row: number) => boolean;
  /** Iterate selected row indices in visible order, skipping gaps. */
  rows: () => Iterable<number>;
  /** Selected exterior edges t, b, l, r. Interior cells return an empty string. Outside returns undefined. */
  edges: (position: Cell) => string | undefined;
}>;
function make(first: Cell, last: Cell, indices?: number[]): SelectionBand {
  const anchor = Object.freeze({ ...first }),
    extent = Object.freeze({ ...last });
  const top = Math.min(anchor.row, extent.row),
    bottom = Math.max(anchor.row, extent.row);
  const left = Math.min(anchor.column, extent.column),
    right = Math.max(anchor.column, extent.column);
  const selected = indices && new Set(indices);
  const hasRow = (row: number) =>
    selected ? selected.has(row) : row >= top && row <= bottom;
  return Object.freeze({
    anchor,
    extent,
    hasRow,
    *rows() {
      if (indices) yield* indices;
      else for (let i = top; i <= bottom; i++) yield i;
    },
    top: indices?.[0] ?? top,
    count: (selected?.size ?? bottom - top + 1) * (right - left + 1),
    disjoint: indices?.length
      ? indices.at(-1)! - indices[0] + 1 !== indices.length
      : false,
    edges: ({ row, column }: Cell) => {
      if (!hasRow(row) || column < left || column > right) return;
      return (
        (hasRow(row - 1) ? "" : "t") +
        (hasRow(row + 1) ? "" : "b") +
        (column === left ? "l" : "") +
        (column === right ? "r" : "")
      );
    },
  });
}
/** Project the perimeter of an inclusive rectangle without materializing its cells. */
export function selectionBand(
  anchor: Cell,
  extent: Cell = anchor,
): SelectionBand {
  return make(
    anchor,
    extent,
    anchor.row < 0 || anchor.column < 0 ? [] : undefined,
  );
}
type Ids = readonly { id: string }[];
// Resolve a former selection through stable source IDs. Only a reorder needs a set.
export function reorder(
  band: SelectionBand,
  prior: Ids,
  next: Ids,
): SelectionBand {
  if (prior === next) return band;
  const ids = new Set<string>();
  const a = prior[band.anchor.row]?.id,
    b = prior[band.extent.row]?.id;
  if (!a || !b) return band;
  prior.forEach((r, i) => {
    if (band.hasRow(i)) ids.add(r.id);
  });
  const indices: number[] = [];
  let anchor = 0,
    extent = 0;
  next.forEach((r, i) => {
    if (ids.has(r.id)) indices.push(i);
    if (r.id === a) anchor = i;
    if (r.id === b) extent = i;
  });
  return make(
    { ...band.anchor, row: anchor },
    { ...band.extent, row: extent },
    indices,
  );
}

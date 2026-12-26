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
// Keep the index set and disjoint-row handling in the record-sort path.
// Worksheet-only bundles need just the constant-space contiguous case.
function make(
  first: Cell,
  last: Cell,
  selected: Pick<SelectionBand, "top" | "hasRow" | "rows" | "disjoint">,
  rowCount: number,
): SelectionBand {
  const { hasRow } = selected;
  const left = Math.min(first.column, last.column),
    right = Math.max(first.column, last.column);
  return Object.freeze({
    anchor: Object.freeze(first),
    extent: Object.freeze(last),
    ...selected,
    count: rowCount * (right - left + 1),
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
  const first = { ...anchor },
    last = { ...extent };
  const top = Math.min(first.row, last.row);
  const bottom =
    first.row < 0 || first.column < 0 ? top - 1 : Math.max(first.row, last.row);
  return make(
    first,
    last,
    {
      top,
      disjoint: false,
      hasRow: (row) => row >= top && row <= bottom,
      *rows() {
        for (let i = top; i <= bottom; i++) yield i;
      },
    },
    bottom - top + 1,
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
  const selected = new Set(indices);
  return make(
    { ...band.anchor, row: anchor },
    { ...band.extent, row: extent },
    {
      top: indices[0] ?? Math.min(anchor, extent),
      disjoint:
        indices.length > 0 &&
        indices.at(-1)! - indices[0] + 1 !== indices.length,
      hasRow: (row) => selected.has(row),
      *rows() {
        yield* indices;
      },
    },
    indices.length,
  );
}

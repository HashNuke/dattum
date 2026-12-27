import {
  checkPosition,
  copyValue,
  type Cell,
  type StoredCell,
  type StoredValue,
} from "./values.js";

/** An inclusive rectangle in a single worksheet. All coordinates are zero-based. */
export type FormulaRange = Readonly<{
  top: number;
  left: number;
  bottom: number;
  right: number;
}>;

/**
 * Read access to one immutable worksheet. IDs must be unique and names unique
 * ignoring case within a snapshot. All three methods must agree on cell contents.
 * Hosts may implement the interface directly to avoid copying large sheets.
 */
export interface FormulaSheet {
  readonly id: string;
  readonly name: string;
  /** Return the stored scalar or formula. A missing cell is undefined. */
  read(at: Cell): StoredValue | undefined;
  /** Enumerate every populated cell once in row-major order. */
  cells(): Iterable<StoredCell>;
  /** Enumerate only populated positions inside the rectangle, once in row-major order. */
  range(bounds: FormulaRange): Iterable<Cell>;
}

// Find the first populated row or column on or after the requested coordinate.
// Empty leading rows must never turn a small SUM into a full-sheet scan.
function lowerBound<T>(
  entries: readonly T[],
  start: number,
  position: (entry: T) => number,
) {
  let lo = 0,
    hi = entries.length;
  while (lo < hi) {
    const mid = Math.floor((lo + hi) / 2);
    if (position(entries[mid]) < start) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}
const rowOf = (entry: Cell) => entry.row;
const columnOf = (entry: Cell) => entry.column;

/**
 * Create a detached, indexed sheet for a standalone calculation. Inputs can be
 * unsorted and are consumed once. Text beginning with "=" remains literal.
 * @throws RangeError for a coordinate outside A1 through XFD1048576.
 * @throws TypeError for an empty ID or name, duplicate coordinate or invalid value.
 * @example
 * const sheet = createFormulaSheet({id: "stock", name: "Stock", cells: [
 *   {row: 0, column: 0, value: 3},
 *   {row: 0, column: 1, value: {formula: "A1*2"}},
 * ]});
 */
export function createFormulaSheet({
  id,
  name,
  cells = [],
}: {
  id: string;
  name: string;
  cells?: Iterable<StoredCell>;
}): FormulaSheet {
  if (!id.trim() || !name.trim())
    throw new TypeError("Expected a sheet ID and name");
  const rows = new Map<number, StoredCell[]>();
  for (const { row, column, value } of cells) {
    checkPosition({ row, column });
    const line = rows.get(row) ?? [];
    line.push(Object.freeze({ row, column, value: copyValue(value) }));
    rows.set(row, line);
  }
  const lines = [...rows.values()].sort((a, b) => a[0].row - b[0].row);
  for (const line of lines) {
    line.sort((a, b) => a.column - b.column);
    for (let i = 1; i < line.length; i++)
      if (line[i - 1].column === line[i].column)
        throw new TypeError("Duplicate cell");
  }
  return Object.freeze({
    id,
    name,
    read({ row, column }: Cell) {
      checkPosition({ row, column });
      const line = rows.get(row);
      if (!line) return undefined;
      const cell = line[lowerBound(line, column, columnOf)];
      return cell?.column === column ? cell.value : undefined;
    },
    *cells() {
      for (const line of lines) yield* line;
    },
    *range({ top, bottom, left, right }: FormulaRange) {
      checkPosition({ row: top, column: left });
      checkPosition({ row: bottom, column: right });
      if (top > bottom || left > right) throw new RangeError("Reversed range");
      for (
        let i = lowerBound(lines, top, (line) => rowOf(line[0]));
        i < lines.length;
        i++
      ) {
        const line = lines[i];
        if (line[0].row > bottom) break;
        for (let j = lowerBound(line, left, columnOf); j < line.length; j++) {
          const { row, column } = line[j];
          if (column > right) break;
          yield { row, column };
        }
      }
    },
  });
}

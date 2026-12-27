import type { StoredCell } from "@dattum/core";

/** Identical amounts, grouping keys and order in both pivot benchmarks. */
export function* pivotCells(rows: number): Generator<StoredCell> {
  for (const [column, value] of [
    "Region",
    "Product",
    "Units",
    "Price",
    "Amount",
  ].entries())
    yield { row: 0, column, value };
  for (let row = 1; row <= rows; row++) {
    yield {
      row,
      column: 0,
      value: "Region " + (Math.floor((row - 1) / 2) % 32),
    };
    yield { row, column: 1, value: row % 2 ? "Coffee" : "Tea" };
    yield { row, column: 2, value: 2 };
    yield { row, column: 3, value: 3 };
    yield {
      row,
      column: 4,
      value: { formula: "C" + (row + 1) + "*D" + (row + 1) },
    };
  }
}

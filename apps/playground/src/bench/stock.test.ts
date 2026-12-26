import { cellBound } from "./compare";
import { it, expect } from "vitest";
import { stock } from "./stock";
import { readStoredCell } from "@dattam/core";
it("replays typed A, B, C and AZ values with a stable workload fingerprint", () => {
  const a = stock(101),
    b = stock(102);
  expect(a.inputDigest).toEqual(stock(101).inputDigest);
  expect(b.inputDigest).not.toEqual(a.inputDigest);
  const sheet = a.workbook.sheets[0];
  expect(
    [0, 1, 2, 3, 51].map((column) =>
      readStoredCell(sheet, { row: 100, column }),
    ),
  ).toEqual(["item-101", 101, true, undefined, 303]);
  expect(cellBound(901, 541)).toBe(12 * 23);
});

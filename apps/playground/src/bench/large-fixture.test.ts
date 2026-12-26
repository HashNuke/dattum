import { it, expect } from "vitest";
import { largeFixture } from "./large-fixture";
import { decodeXlsx } from "../../../../packages/xlsx/src/import.js";
import { readStoredCell } from "@dattam/core";
it("builds deterministic four-field packages with a distant column independently of the writer", async () => {
  const bytes = largeFixture(100);
  expect(bytes).toEqual(largeFixture(100));
  const { workbook } = await decodeXlsx(bytes);
  const sheet = workbook.sheets[0];
  expect(sheet.rows).toBe(100);
  expect(sheet.columns).toBe(52);
  expect(readStoredCell(sheet, { row: 99, column: 51 })).toBe(300);
  expect(readStoredCell(sheet, { row: 0, column: 0 })).toBe("item-1");
  expect(() => largeFixture(100001)).toThrow();
});

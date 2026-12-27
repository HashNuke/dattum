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

it("measures a skipped attribute on each row against the same worksheet", async () => {
  const ordinary = await decodeXlsx(largeFixture(100));
  expect(ordinary.compatibility).toBeUndefined();
  expect(ordinary.blocked).toEqual([]);
  const bytes = largeFixture(100, true);
  expect(bytes).toEqual(largeFixture(100, true));
  const annotated = await decodeXlsx(bytes);
  expect(annotated.workbook).toEqual(ordinary.workbook);
  expect(annotated.compatibility).toMatchObject({
    partCount: 1,
    parts: [{ root: "worksheet", ignoredAttributes: 100, blocksCopy: true }],
  });
  expect(annotated.blocked.join()).toMatch(/compatibility markup/i);
});

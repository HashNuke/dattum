import { unzipSync } from "fflate";
import { makeInventory } from "../../../../packages/xlsx/src/inventory.js";
import { it, expect } from "vitest";
import { largeFixture } from "./large-fixture";
import { decodeXlsx } from "../../../../packages/xlsx/src/import.js";
import { readStoredCell } from "@dattum/core";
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
  const bytes = largeFixture(100, "unknown");
  expect(bytes).toEqual(largeFixture(100, "unknown"));
  const annotated = await decodeXlsx(bytes);
  expect(annotated.workbook).toEqual(ordinary.workbook);
  expect(annotated.compatibility).toMatchObject({
    partCount: 1,
    parts: [{ root: "worksheet", ignoredAttributes: 100, blocksCopy: true }],
  });
  expect(annotated.blocked.join()).toMatch(/compatibility markup/i);
});

it("measures an Office descent on every row and still permits a confirmed copy", async () => {
  const base = await decodeXlsx(largeFixture(100));
  const bytes = largeFixture(100, "office");
  expect(bytes).toEqual(largeFixture(100, "office"));
  const annotated = await decodeXlsx(bytes);
  expect(annotated.workbook).toEqual(base.workbook);
  expect(annotated.compatibility).toMatchObject({
    partCount: 1,
    parts: [{ root: "worksheet", ignoredAttributes: 100, blocksCopy: false }],
  });
  expect(annotated.blocked).toEqual([]);
  expect(annotated.warnings.join()).toMatch(/Office metadata/);
});

it.each(["plain", "unknown", "office"] as const)(
  "changes only ZIP storage in the %s benchmark",
  async (annotation) => {
    const ordinary = largeFixture(100, annotation);
    const wide = largeFixture(100, annotation, "zip64");
    expect(await makeInventory(wide)).toMatchObject({
      zip64: { directory: true, entries: 1 },
    });
    expect(largeFixture(100, annotation, "zip32")).toEqual(ordinary);
    expect(wide).toEqual(largeFixture(100, annotation, "zip64"));
    // Two size fields in each header plus the end record and locator.
    expect(wide.length).toBe(ordinary.length + 116);
    expect(unzipSync(wide)).toEqual(unzipSync(ordinary));
    expect(await decodeXlsx(wide)).toEqual(await decodeXlsx(ordinary));
  },
);

import { readFileSync } from "node:fs";
import { strFromU8, unzipSync } from "fflate";
import { readStoredCell } from "@dattum/core";
import { expect, it } from "vitest";
import { decodeXlsx } from "./src/import.js";

it.each(["strict", "transitional"])(
  "keeps a styled blank and real data outside a stale %s declaration",
  async (dialect) => {
    const bytes = new Uint8Array(
      readFileSync(
        new URL("./fixtures/dimensions-" + dialect + ".xlsx", import.meta.url),
      ),
    );
    const parts = unzipSync(bytes);
    const sheet = (n: number) =>
      strFromU8(parts["xl/worksheets/sheet" + n + ".xml"]);
    expect(sheet(1)).toContain('<dimension ref="A1:E3"/>');
    expect(sheet(2)).toContain('<dimension ref="A1"/>');
    expect(sheet(2).match(/<c r="[^"]+"/g)).toEqual([
      '<c r="A1"',
      '<c r="B3"',
      '<c r="F9"',
    ]);
    expect(sheet(2)).toContain('<c r="B3" s="1"/>');
    expect(sheet(2)).toContain('<c r="F9" t="s"><v>3</v></c>');
    const {
      workbook,
      activeSheetId,
      dialect: observed,
    } = await decodeXlsx(bytes);
    expect(observed).toBe(dialect);
    const [orders, catalog] = workbook.sheets;
    expect(activeSheetId).toBe(catalog.id);
    expect([orders.name, catalog.name]).toEqual(["Orders", "Catalog"]);
    expect(readStoredCell(catalog, { row: 8, column: 5 })).toBe("Water");
    expect(readStoredCell(catalog, { row: 2, column: 1 })).toBeUndefined();
    expect(readStoredCell(orders, { row: 2, column: 2 })).toMatchObject({
      formula: "B3*2",
      cached: 12,
    });
  },
);

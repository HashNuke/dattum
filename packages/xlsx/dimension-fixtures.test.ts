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

it.each(["strict", "transitional"])(
  "limits the exact %s fixture changes to Catalog’s range and B3 value",
  async (dialect) => {
    const load = (kind: string) =>
      new Uint8Array(
        readFileSync(
          new URL(
            "./fixtures/" + kind + "-" + dialect + ".xlsx",
            import.meta.url,
          ),
        ),
      );
    const stale = unzipSync(load("dimensions"));
    const bytes = load("exact-ranges");
    const parts = unzipSync(bytes);
    const catalog = "xl/worksheets/sheet2.xml";
    expect(Object.keys(parts)).toEqual(Object.keys(stale));
    for (const [path, part] of Object.entries(stale)) {
      if (path !== catalog) expect(parts[path]).toEqual(part);
    }
    const xml = strFromU8(parts[catalog]);
    expect(xml).toBe(
      strFromU8(stale[catalog])
        .replace('<dimension ref="A1"/>', '<dimension ref="A1:F9"/>')
        .replace('<c r="B3" s="1"/>', '<c r="B3" s="1"><v>0.125</v></c>'),
    );
    const file = await decodeXlsx(bytes);
    expect(file.dialect).toBe(dialect);
    expect(file.blocked).toEqual([]);
    expect(file.activeSheetId).toBe("19");
    expect(file.sheetDimensions).toEqual([
      {
        sheetId: "74",
        declaration: { status: "valid", ref: "A1:E3" },
        cellRecords: "A1:E3",
      },
      {
        sheetId: "19",
        declaration: { status: "valid", ref: "A1:F9" },
        cellRecords: "A1:F9",
      },
    ]);
    const active = file.workbook.sheets[1];
    expect(readStoredCell(active, { row: 2, column: 1 })).toBe(0.125);
    expect(readStoredCell(active, { row: 8, column: 5 })).toBe("Water");
  },
);

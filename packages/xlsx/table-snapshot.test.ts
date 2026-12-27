import { createWorkbook, readStoredCell, type Workbook } from "@dattum/core";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { expect, it } from "vitest";
import { decodeXlsx } from "./src/import.js";
import { encodeXlsx } from "./src/export.js";
import { readTables } from "./src/table-parts.js";
import { strict, transitional } from "./src/vocabulary.js";
import { tableSample } from "./table-sample.js";

const book = createWorkbook([
  {
    id: "s",
    name: "Sales",
    cells: [
      { row: 0, column: 0, value: "Product" },
      { row: 1, column: 0, value: "Tea" },
      { row: 0, column: 2, value: "Amount" },
      { row: 1, column: 2, value: 2 },
    ],
  },
]);

function read(input: Workbook, definitions: string[] = []) {
  const paths = definitions.map((_, i) => "xl/tables/table" + (i + 1) + ".xml");
  const parts = new Map(
    paths.map((path, i) => [path, strToU8(definitions[i])]),
  );
  const blocked = new Set<string>();
  const result = readTables(
    input,
    parts,
    paths.length ? new Map([["s", paths]]) : new Map(),
    blocked,
    new Set(paths),
    strict,
  );
  return { result, blocked: [...blocked] };
}

function table(id: number, name: string, ref: string, header: string) {
  return (
    '<table xmlns="' +
    strict.sheetNS +
    '" id="' +
    id +
    '" displayName="' +
    name +
    '" ref="' +
    ref +
    '">' +
    '<tableColumns count="1"><tableColumn id="1" name="' +
    header +
    '"/></tableColumns></table>'
  );
}

it("owns a received snapshot even without applicable table parts", () => {
  const input = structuredClone(book);
  const { result, blocked } = read(input);
  expect(result).toStrictEqual(book);
  expect(result).not.toBe(input);
  expect(Object.isFrozen(result)).toBe(true);
  expect(blocked).toEqual([]);
  expect(() => read({ ...input, revision: 1 })).toThrow(/revision/i);
  expect(() =>
    read({ ...input, revision: -1 }, [table(1, "Orders", "A1:A2", "Product")]),
  ).toThrow(/revision/i);
});

it("keeps earlier and later valid table bindings when one definition is rejected", () => {
  const { result, blocked } = read(book, [
    table(1, "Products", "A1:A2", "Product"),
    table(2, "products", "C1:C2", "Amount"),
    table(3, "Totals", "C1:C2", "Amount"),
  ]);
  expect(result.tables?.map((t) => [t.name, t.ids])).toEqual([
    ["Products", ["Products:0:1"]],
    ["Totals", ["Totals:0:1"]],
  ]);
  expect(blocked).toEqual([
    "Imported tables require the original package for preservation.",
    "Unsupported table definition. Table binding omitted.",
  ]);
  expect(result.revision).toBe(0);
  expect(result.sheets).toBe(book.sheets);
});

for (const profile of [strict, transitional]) {
  it(
    "keeps a hidden " +
      profile.dialect +
      " calculated table and its stale source cache",
    async () => {
      const parts = unzipSync(
        encodeXlsx(tableSample(), "formatted", undefined, profile.dialect),
      );
      const xml = (path: string, from: string, to: string) => {
        const part = strFromU8(parts[path]);
        expect(part).toContain(from);
        parts[path] = strToU8(part.replace(from, to));
      };
      xml(
        "xl/workbook.xml",
        '<sheet name="Sales"',
        '<sheet state="hidden" name="Sales"',
      );
      xml("xl/worksheets/sheet1.xml", "<f>B5*C5</f>", "<f>B5*C5</f><v>999</v>");
      const { workbook, blocked } = await decodeXlsx(
        zipSync(parts, { mtime: Date.now() }),
        true,
      );
      expect(workbook.revision).toBe(0);
      expect(workbook.sourceHiddenSheets).toEqual({ hidden: 1, veryHidden: 0 });
      expect(workbook.tables?.map((t) => [t.sheetId, t.ids])).toEqual([
        ["1", ["SalesData:0:4", "SalesData:0:5"]],
        ["2", ["Inventory:0:1", "Inventory:0:2"]],
      ]);
      expect(readStoredCell(workbook.sheets[0], { row: 4, column: 3 })).toEqual(
        { formula: "B5*C5", cached: 999 },
      );
      expect(blocked.join()).toContain("Imported tables");
      expect(blocked.join()).not.toContain("omitted");
    },
  );
}

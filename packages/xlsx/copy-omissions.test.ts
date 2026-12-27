import { readFileSync } from "node:fs";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { expect, it } from "vitest";
import { readStoredCell } from "@dattam/core";
import { decodeXlsx } from "./src/import.js";
import { exportXlsx } from "./src/index.js";

const sheet = "xl/worksheets/sheet1.xml";
const book = "xl/workbook.xml";
const shared = "xl/sharedStrings.xml";

// Exercise omissions in otherwise ordinary files before considering
// additional Office metadata. Both controls have an arithmetic formula.
for (const dialect of ["strict", "transitional"]) {
  const base = new Uint8Array(
    readFileSync(
      new URL("./fixtures/dialect-" + dialect + ".xlsx", import.meta.url),
    ),
  );
  function edit(part: string, old: string, value: string) {
    const files = unzipSync(base);
    const xml = strFromU8(files[part]);
    expect(xml.split(old)).toHaveLength(2);
    files[part] = strToU8(xml.replace(old, value));
    return decodeXlsx(zipSync(files, { mtime: new Date(2000, 0, 1) }));
  }

  it.each(['cm="0"', 'vm="0"', 'vm="3"', 'cm="1" vm="2"'])(
    "withholds a " + dialect + " copy when an effective cell carries %s",
    async (attrs) => {
      const result = await edit(sheet, '<c r="B1"', '<c r="B1" ' + attrs);
      expect(
        readStoredCell(result.workbook.sheets[0], { row: 0, column: 1 }),
      ).toBe(5);
      expect(result.blocked.join()).toMatch(/cell metadata/i);
      await expect(
        exportXlsx(result.workbook, {
          mode: "data-only",
          blocked: result.blocked,
        }),
      ).rejects.toMatchObject({ code: "invalid" });
    },
  );

  it.each([
    'fullPrecision="0"',
    'fullPrecision="false"',
    'iterate="1"',
    'iterate="true"',
  ])(
    "withholds a " + dialect + " copy on calculation mode %s",
    async (attrs) => {
      const result = await edit(
        book,
        "</workbook>",
        "<calcPr " + attrs + "/></workbook>",
      );
      expect(result.blocked.join()).toMatch(/calculation settings/i);
    },
  );
  it(
    "accepts explicit default calculation settings in " + dialect,
    async () => {
      expect(
        (
          await edit(
            book,
            "</workbook>",
            '<calcPr fullPrecision="true" iterate="0"/></workbook>',
          )
        ).blocked,
      ).toEqual([]);
    },
  );
  it.each(["1", "true"])(
    "refuses a " + dialect + " worksheet with hidden-by-default rows (%s)",
    async (value) => {
      await expect(
        edit(
          sheet,
          "<sheetData>",
          '<sheetFormatPr defaultRowHeight="15" zeroHeight="' +
            value +
            '"/><sheetData>',
        ),
      ).rejects.toMatchObject({ code: "unsupported" });
    },
  );
  it.each([
    [
      "<sheetData>",
      '<sheetFormatPr defaultRowHeight="21" zeroHeight="false"/><sheetData>',
    ],
    ['<row r="2">', '<row r="2" ht="21" customHeight="1">'],
  ])(
    "warns when " + dialect + " omits a stored height on %s",
    async (needle, replacement) => {
      const result = await edit(sheet, needle, replacement);
      expect(result.blocked).toEqual([]);
      expect(result.warnings.join()).toMatch(/row height/i);
    },
  );
  it.each([
    [sheet, '</is></c>\n      <c r="B2"'],
    [shared, "</si>"],
  ])(
    "warns about omitted " + dialect + " phonetic runs in %s",
    async (part, close) => {
      const result = await edit(
        part,
        close,
        '<rPh sb="0" eb="1"><t>Reading</t></rPh>' + close,
      );
      expect(result.warnings.join()).toMatch(/phonetic/i);
      expect(result.blocked).toEqual([]);
      expect(
        readStoredCell(result.workbook.sheets[0], { row: 0, column: 0 }),
      ).toEqual("Coffee");
      expect(
        readStoredCell(result.workbook.sheets[0], { row: 1, column: 0 }),
      ).not.toContain("Reading");
    },
  );
}

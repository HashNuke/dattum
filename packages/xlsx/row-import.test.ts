import { it, expect } from "vitest";
import { readFileSync } from "node:fs";
import { unzipSync, zipSync, strFromU8, strToU8 } from "fflate";
import { numberFormatAt, storedCells, type Workbook } from "@dattam/core";
import { decodeXlsx } from "./src/import.js";

const source = new Uint8Array(
  readFileSync(new URL("./fixtures/calc-row.xlsx", import.meta.url)),
);
const code = (book: Workbook, row: number, column: number) =>
  numberFormatAt(book, { sheetId: book.sheets[0].id, row, column });
function rewrite(edit: (xml: string) => string) {
  const files = unzipSync(source),
    name = "xl/worksheets/sheet1.xml";
  const xml = strFromU8(files[name]);
  const changed = edit(xml);
  expect(changed).not.toBe(xml);
  files[name] = strToU8(changed);
  return zipSync(files);
}
it("reads Calc row and column defaults, blank cells at XFD and a General exception", async () => {
  const { workbook: b, warnings } = await decodeXlsx(source);
  expect([...storedCells(b.sheets[0])]).toHaveLength(6);
  expect(b.formats).toHaveLength(4);
  expect(code(b, 1, 1)).toBe("0.00");
  expect(code(b, 1, 2)).toBe("0.00");
  expect(code(b, 2, 16383)).toBe("0.0%");
  expect(code(b, 2, 2)).toBe("General");
  expect(code(b, 3, 1)).toBe("0.0%");
  expect(warnings.join()).not.toContain("Row style defaults are omitted");
});
it.each([
  ['s="2" customFormat="true"', "0.00"],
  ['s="2" customFormat="1"', "0.00"],
  ['s="2" customFormat="false"', "0.0%"],
  ['s="2"', "0.0%"],
  ['customFormat="true"', "General"],
  ['s="0" customFormat="1"', "General"],
])("resolves Calc inheritance for %s", async (row, expected) => {
  const { workbook: b } = await decodeXlsx(
    rewrite((x) =>
      x
        .replace('s="2" customFormat="true"', row)
        .replace('r="B2" s="3"', 'r="B2"')
        .replace('r="A2" s="2"', 'r="A2" s="0"'),
    ),
  );
  expect(code(b, 1, 1)).toBe(expected);
  expect(code(b, 1, 0)).toBe("General");
});
it("keeps a repeated explicit reset above adjacent, different row defaults", async () => {
  const { workbook: b } = await decodeXlsx(
    rewrite((x) =>
      x
        .replace('r="B2" s="3"', 'r="B2" s="0"')
        .replace('r="B3" s="1"', 'r="B3" s="0"'),
    ),
  );
  expect([1, 2].map((row) => code(b, row, 1))).toEqual(["General", "General"]);
  expect(code(b, 2, 0)).toBe("0.0%");
});
it("coalesces repeated full rows and drops all number formats on run overflow", async () => {
  for (const alternate of [false, true]) {
    const { workbook: b, warnings } = await decodeXlsx(
      rewrite((x) =>
        x.replace(
          /<sheetData>.*?<\/sheetData>/,
          "<sheetData>" +
            Array.from(
              { length: 1050 },
              (_, i) =>
                '<row r="' +
                (i + 1) +
                '" customFormat="1" s="' +
                (alternate && i % 2 ? 1 : 2) +
                '"/>',
            ).join("") +
            "</sheetData>",
        ),
      ),
    );
    if (alternate) {
      expect(warnings.join()).toContain("range limit");
      expect(b.formats ?? []).toHaveLength(0);
    } else {
      expect(b.formats).toHaveLength(2);
      expect(code(b, 1049, 1)).toBe("0.00");
      expect(code(b, 1050, 1)).toBe("0.0%");
    }
  }
});
it("rejects malformed row style indices and flags", async () => {
  for (const attr of ['s="-1" customFormat="1"', 's="2" customFormat="maybe"'])
    await expect(
      decodeXlsx(rewrite((x) => x.replace('s="2" customFormat="true"', attr))),
    ).rejects.toThrow(/style|format/i);
});
it.each(["0", "999"])(
  "does not charge empty General rows against the format limit with column XF %s",
  async (style) => {
    const { workbook: b, warnings } = await decodeXlsx(
      rewrite((x) =>
        x
          .replace('style="1"', 'style="' + style + '"')
          .replace(
            /<sheetData>.*?<\/sheetData>/,
            '<sheetData><row r="1"><c r="B1" s="1"><v>0.125</v></c></row>' +
              Array.from(
                { length: 1024 },
                (_, i) =>
                  '<row r="' + (i * 2 + 2) + '" customFormat="1" s="0"/>',
              ).join("") +
              "</sheetData>",
          ),
      ),
    );
    expect(warnings.join()).not.toContain("range limit");
    expect(code(b, 0, 1)).toBe("0.0%");
  },
);

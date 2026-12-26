import { it, expect } from "vitest";
import { readFileSync } from "node:fs";
import { unzipSync, zipSync, strFromU8, strToU8 } from "fflate";
import { storedCells, numberFormatAt, type Workbook } from "@dattam/core";
import { decodeXlsx } from "./src/import.js";

const source = new Uint8Array(
  readFileSync(new URL("./fixtures/calc-column.xlsx", import.meta.url)),
);
const code = (book: Workbook, row: number, column = 1) =>
  numberFormatAt(book, { sheetId: book.sheets[0].id, row, column });
function rewrite(from: string, to: string) {
  const files = unzipSync(source),
    name = "xl/worksheets/sheet1.xml";
  const xml = strFromU8(files[name]);
  expect(xml).toContain(from);
  files[name] = strToU8(xml.replace(from, to));
  return zipSync(files);
}
it("reads a Calc column default, explicit General and future formatted blanks sparsely", async () => {
  const { workbook: b, warnings } = await decodeXlsx(source);
  expect([...storedCells(b.sheets[0])].map((c) => c.value)).toEqual([
    "Rate",
    0.125,
    0.125,
    0.125,
    "007",
  ]);
  expect(code(b, 1, 0)).toBe("General");
  expect(code(b, 1)).toBe("0.0%");
  expect(code(b, 2)).toBe("General");
  expect(code(b, 4)).toBe("0.0%");
  expect(code(b, 1048575)).toBe("0.0%");
  expect(b.formats!.length).toBeLessThan(5);
  expect(warnings.join()).toMatch(/unsupported number format/i);
});
it("distinguishes a missing style from explicit XF zero in a formatted column", async () => {
  const { workbook: inherited } = await decodeXlsx(
    rewrite('r="B3" s="2"', 'r="B3"'),
  );
  const { workbook: reset } = await decodeXlsx(
    rewrite('r="B3" s="2"', 'r="B3" s="0"'),
  );
  expect(code(inherited, 2)).toBe("0.0%");
  expect(code(reset, 2)).toBe("General");
  const { workbook: unknown, warnings } = await decodeXlsx(
    rewrite('r="B3" s="2"', 'r="B3" s="999"'),
  );
  expect(code(unknown, 2)).toBe("General");
  expect(warnings.join()).toContain("Unsupported number format");
});
it("rejects malformed or overlapping column ranges and reports omitted row defaults", async () => {
  for (const bad of [
    'max="2" min="0"',
    'max="2" min="3"',
    'max="16385" min="1"',
    'max="2" min="1e0"',
  ])
    await expect(decodeXlsx(rewrite('max="2" min="2"', bad))).rejects.toThrow();
  await expect(
    decodeXlsx(rewrite("</cols>", '<col min="2" max="3" style="1"/></cols>')),
  ).rejects.toThrow();
  const { warnings } = await decodeXlsx(
    rewrite('customFormat="false"', 'customFormat="true" s="1"'),
  );
  expect(warnings.join()).toMatch(/row (style|format)/i);
});
it("remembers a General column even when the normal XF is not General", async () => {
  const files = unzipSync(source);
  const path = "xl/worksheets/sheet1.xml",
    styles = "xl/styles.xml";
  files[styles] = strToU8(
    strFromU8(files[styles]).replace(
      '<cellXfs count="4"><xf numFmtId="164"',
      '<cellXfs count="4"><xf numFmtId="165"',
    ),
  );
  const input = strFromU8(files[path])
    .replace('r="B3" s="2"', 'r="B3"')
    .replace('r="B2" s="1"', 'r="B2" s="0"');
  for (const style of ["2", "999"]) {
    files[path] = strToU8(input.replace('style="1"', 'style="' + style + '"'));
    const { workbook: b } = await decodeXlsx(zipSync(files));
    expect(code(b, 1)).toBe("0.0%");
    expect(code(b, 2)).toBe("General");
    expect(code(b, 4)).toBe("General");
  }
});

import { it, expect } from "vitest";
import { readFileSync } from "node:fs";
import { unzipSync, zipSync, strFromU8, strToU8 } from "fflate";
import { storedCells, projectWorksheet, numberFormatAt } from "@dattum/core";
import { decodeXlsx } from "./src/import.js";
const calc = () =>
  new Uint8Array(
    readFileSync(new URL("./fixtures/calc-numbers.xlsx", import.meta.url)),
  );
it("recovers independent Calc numeric XF displays without changing raw values", async () => {
  const { workbook: b, warnings } = await decodeXlsx(calc());
  expect([...storedCells(b.sheets[0])].map((c) => c.value)).toEqual([
    0.125, 1234.5, 45352, 0.5, 45.25,
  ]);
  const at = { row: 0, column: 0 };
  expect(
    projectWorksheet(b, b.sheets[0].id, at, {
      ...at,
      rows: 1,
      columns: 5,
    }).rows[0].cells.map((c) => c.text),
  ).toEqual(["12.5%", "$1,234.50", "2024-03-01", "12:00:00", "45.25"]);
  expect(warnings.join()).toMatch(/style/i);
});
function rewrite(file: string, find: string, replace: string) {
  const files = unzipSync(calc());
  const text = strFromU8(files[file]);
  expect(text).toContain(find);
  files[file] = strToU8(text.replace(find, replace));
  return zipSync(files);
}
it("diagnoses unsupported code, locale dependent built-in and missing XF", async () => {
  for (const data of [
    rewrite("xl/styles.xml", "[$-409]0.0%", "[Blue]0"),
    rewrite("xl/styles.xml", '<xf numFmtId="165"', '<xf numFmtId="14"'),
    rewrite("xl/worksheets/sheet1.xml", 's="1"', 's="900"'),
  ]) {
    const { workbook, warnings } = await decodeXlsx(data);
    expect(
      numberFormatAt(workbook, {
        row: 0,
        column: 0,
        sheetId: workbook.sheets[0].id,
      }),
    ).toBe("General");
    expect(warnings.join()).toMatch(/unsupported number format/i);
  }
});

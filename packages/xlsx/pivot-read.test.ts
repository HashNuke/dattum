import { readFileSync } from "node:fs";
import { it, expect } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { decodeXlsx } from "./src/import.js";
const file = new Uint8Array(
  readFileSync("packages/xlsx/fixtures/calc-pivot.xlsx"),
);
it("reads Calc's local sum definition while keeping preservation blocked", async () => {
  const loaded = await decodeXlsx(file);
  expect(loaded.pivot).toMatchObject({
    sourceSheetId: "1",
    sheetId: "2",
    range: "A1:E5",
    definition: {
      row: "Region",
      column: "Product",
      value: "Amount",
      aggregate: "sum",
    },
  });
  expect(loaded.blocked.join()).toContain("Pivot");
});
it.each([
  [
    "pivotCache/pivotCacheDefinition1.xml",
    "<worksheetSource ",
    '<worksheetSource r:id="rId123" ',
  ],
  ["worksheets/sheet1.xml", "<v>9</v>", "<f>9+Summary!D5</f><v>49.5</v>"],
  [
    "pivotCache/pivotCacheDefinition1.xml",
    'type="worksheet"',
    'type="external"',
  ],
  ["pivotTables/pivotTable1.xml", 'subtotal="sum"', 'subtotal="count"'],
  ["pivotTables/pivotTable1.xml", '<item x="0"', '<item h="1" x="0"'],
  ["pivotCache/pivotCacheRecords1.xml", '<x v="0"', '<x v="1"'],
  [
    "workbook.xml",
    "</pivotCaches>",
    '<pivotCache cacheId="2" r:id="rId6"/></pivotCaches>',
  ],
])("does not bind an unsupported report in %s", async (fileName, a, b) => {
  const parts = unzipSync(file),
    part = "xl/" + fileName;
  parts[part] = strToU8(strFromU8(parts[part]).replace(a, b));
  const loaded = await decodeXlsx(zipSync(parts));
  expect(loaded.pivot).toBeUndefined();
  expect(loaded.warnings.join()).toContain("Pivot");
});
it("keeps preservation blocked when all pivot parts move", async () => {
  const parts = unzipSync(file);
  const rename = (s: string) =>
    s
      .replaceAll("pivotTables/", "reports/")
      .replaceAll("pivotCache/", "history/")
      .replaceAll("pivotTable1.xml", "summary1.xml")
      .replaceAll("pivotCacheDefinition1.xml", "definitions1.xml")
      .replaceAll("pivotCacheRecords1.xml", "rows1.xml");
  const moved = Object.fromEntries(
    Object.entries(parts).map(([key, v]) => [
      rename(key),
      strToU8(rename(strFromU8(v))),
    ]),
  );
  const result = await decodeXlsx(zipSync(moved));
  expect(result.blocked.join()).toContain("Pivot");
  expect(result.pivot?.definition.value).toBe("Amount");
  expect(result.observedParts.map((x) => x.path)).toContain(
    "xl/reports/summary1.xml",
  );
  const broken = "xl/history/rows1.xml";
  moved[broken] = strToU8(
    strFromU8(moved[broken]).replace('<x v="0"', '<x v="1"'),
  );
  const unsupported = await decodeXlsx(zipSync(moved));
  expect(unsupported.blocked.join()).toContain("Pivot");
  expect(unsupported.pivot).toBeUndefined();
});

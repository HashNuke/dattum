import { readFileSync } from "node:fs";
import { expect, it } from "vitest";
import { unzipSync, zipSync, strFromU8, strToU8 } from "fflate";
import { storedCells, address } from "@dattum/core";
import { decodeXlsx } from "./src/import.js";
const fixture = (name = "stock") =>
  new Uint8Array(
    readFileSync(new URL("./fixtures/" + name + ".xlsx", import.meta.url)),
  );
it("decodes a hand-written workbook with sparse typed values", async () => {
  const { workbook, warnings } = await decodeXlsx(fixture());
  expect(workbook.sheets.map((s) => s.name)).toEqual([
    "Stock",
    "Orders",
    "Empty",
  ]);
  expect(
    workbook.sheets.map((s) =>
      Object.fromEntries([...storedCells(s)].map((c) => [address(c), c.value])),
    ),
  ).toEqual([
    {
      A1: "茶 pot",
      B1: 0,
      C1: false,
      E1: "=text",
      F1: "007",
      A3: "",
      B3: { error: "#N/A" },
    },
    { B2: 5, C2: { formula: "B2*2", cached: 10 }, D2: { formula: "B2+1" } },
    {},
  ]);
  expect(warnings.join()).toMatch(/rich text/i);
});
it("reads LibreOffice shared strings and reports formatting", async () => {
  const { workbook, warnings } = await decodeXlsx(fixture("calc"));
  expect([...storedCells(workbook.sheets[0])].map((c) => c.value)).toEqual([
    "id",
    "cell",
  ]);
  expect(warnings.join()).toMatch(/format/i);
});
it.each([
  ["xl/worksheets/sheet2.xml", "<v>5</v>", "<v>5<foo/>1</v>"],
  ["xl/worksheets/sheet2.xml", "<f>B2*2</f>", "<f>B2<foo/>1</f>"],
  ["xl/_rels/workbook.xml.rels", "sharedStrings.xml", "other.xml"],
  ["xl/worksheets/sheet1.xml", 'r="B1"', 'r="A1"'],
  ["xl/worksheets/sheet1.xml", 'r="B1"', 'r="XFE1"'],
  ["xl/worksheets/sheet1.xml", "<v>1</v>", "<v>7</v>"],
  ["xl/worksheets/sheet1.xml", "<v>0</v>", "<v>NaN</v>"],
  ["xl/worksheets/sheet2.xml", "<f>", '<f t="shared">'],
  ["xl/worksheets/sheet2.xml", "<f>", '<f t="array">'],
  ["xl/workbook.xml", "<workbook", "<!DOCTYPE workbook><workbook"],
  ["xl/workbook.xml", 'r:id="r1"', 'r:id="r0"'],
  ["xl/_rels/workbook.xml.rels", 'Id="r0"', 'Id="r0" TargetMode="External"'],
  ["xl/sharedStrings.xml", "007", "x".repeat(32768)],
])("rejects malformed or unsupported %s (%#)", async (path, before, after) => {
  const files = unzipSync(fixture());
  files[path] = strToU8(strFromU8(files[path]).replace(before, after));
  await expect(decodeXlsx(zipSync(files))).rejects.toThrow();
});
it("preserves empty inline strings written by openpyxl", async () => {
  const files = unzipSync(fixture());
  const path = "xl/worksheets/sheet1.xml";
  files[path] = strToU8(strFromU8(files[path]).replace("<is><t></t></is>", ""));
  const { workbook } = await decodeXlsx(zipSync(files));
  expect([...storedCells(workbook.sheets[0])]).toContainEqual({
    row: 2,
    column: 0,
    value: "",
  });
});
it("reads the independent Calc typed workbook at the expected coordinates", async () => {
  const { workbook } = await decodeXlsx(fixture("typed-calc"));
  expect(workbook.sheets.map((s) => s.name)).toEqual(["Items", "Spare"]);
  expect([...storedCells(workbook.sheets[0])]).toEqual([
    { row: 0, column: 0, value: "Café" },
    { row: 1, column: 2, value: 12 },
    { row: 1, column: 3, value: { formula: "C2*2", cached: 24 } },
  ]);
  expect([...storedCells(workbook.sheets[1])]).toEqual([]);
});
it("preserves typed caches and refuses grouped formulas without dropping group metadata", async () => {
  const entries = unzipSync(fixture()),
    part = "xl/worksheets/sheet2.xml";
  const original = strFromU8(entries[part]);
  for (const attr of [
    't="shared" si="1"',
    't="array" ref="C2:C3"',
    'ref="C2:C3"',
    'si="1"',
  ]) {
    entries[part] = strToU8(original.replace("<f>", "<f " + attr + ">"));
    await expect(decodeXlsx(zipSync(entries))).rejects.toThrow();
  }
  for (const [type, raw, cached] of [
    ["str", "text", "text"],
    ["b", "0", false],
    ["e", "#N/A", { error: "#N/A" }],
  ] as const) {
    entries[part] = strToU8(
      original.replace(
        '<c r="C2"><f>B2*2</f><v>10',
        '<c r="C2" t="' + type + '"><f>_xlfn.FILTER(A1:B2,B1:B2)</f><v>' + raw,
      ),
    );
    const result = await decodeXlsx(zipSync(entries));
    expect(result.blocked.length).toBeGreaterThan(0);
    expect([...storedCells(result.workbook.sheets[1])][1].value).toEqual({
      formula: "_xlfn.FILTER(A1:B2,B1:B2)",
      cached,
    });
  }
});

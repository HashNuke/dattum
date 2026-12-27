import { readFileSync } from "node:fs";
import { strFromU8, strToU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { createWorkbook } from "@dattum/core";
import { decodeXlsx } from "./src/import.js";
import { preserveSheet } from "./src/preserve-sheet.js";
import { strict, transitional } from "./src/vocabulary.js";
import { PreservationIssue } from "./src/preserve-xml.js";

const indexes = { styles: 2, strings: 1 };
for (const profile of [strict, transitional]) {
  for (const name of ["dialect", "metadata"]) {
    it(`changes only value text and saved results in ${name} ${profile.dialect}`, async () => {
      const archive = new Uint8Array(
        readFileSync(
          new URL(
            "./fixtures/" + name + "-" + profile.dialect + ".xlsx",
            import.meta.url,
          ),
        ),
      );
      const sheet = (await decodeXlsx(archive)).workbook.sheets[0];
      const bytes = unzipSync(archive)["xl/worksheets/sheet1.xml"];
      const original = strFromU8(bytes);
      const edits = new Map<string, number | boolean>([
        ["B1", 8],
        ["D1", false],
        ["E1", 0.25],
      ]);
      const result = preserveSheet(indexes, bytes, profile, sheet, edits);
      expect(result).toMatchObject({ formulas: 1, caches: 1 });
      const text = strFromU8(result.bytes);
      const expected = original
        .replace("<v>5</v>", "<v>8</v>")
        .replace("<v>10</v>", "")
        .replace("<v>1</v>", "<v>0</v>")
        .replace("<v>0.125</v>", "<v>0.25</v>");
      expect(text).toBe(expected);
      expect(
        text
          .replace("<v>8</v>", "<v>5</v>")
          .replace("</f>", "</f><v>10</v>")
          .replace('t="b"><v>0</v>', 't="b"><v>1</v>')
          .replace("<v>0.25</v>", "<v>0.125</v>"),
      ).toBe(original);
      expect(edits.size).toBe(3);
      expect(strFromU8(bytes)).toBe(original);
    });
  }
}
const namespace = strict.sheetNS;
const sheet = (expr = "SUM($A$1:A1)") =>
  createWorkbook([
    {
      id: "s",
      name: "Order",
      cells: [
        { row: 0, column: 0, value: 5 },
        { row: 0, column: 1, value: { formula: expr, cached: 5 } },
      ],
    },
  ]).sheets[0];
const cells =
  '<c r="A1"><v>05.0</v></c><c r="B1"><f>SUM($A$1:A1)</f><v>5</v></c>';
const original =
  '<worksheet xmlns="' +
  namespace +
  '"><sheetData><row r="1">' +
  cells +
  "</row></sheetData></worksheet>";
const change = new Map([["A1", 8]]);
it("drops every numeric result even on a worksheet without literal edits", () => {
  const result = preserveSheet(
    indexes,
    strToU8(original),
    strict,
    sheet(),
    undefined,
  );
  expect(strFromU8(result.bytes)).toBe(
    original.replace("</f><v>5</v>", "</f>"),
  );
  expect(result.caches).toBe(1);
});
it("handles qualified sheet names, uncached downstream formulas and untouched text", () => {
  const text =
    '\ufeff<o:worksheet xmlns:o="' +
    namespace +
    '"><o:sheetData>\r\n<!--☕ <c r="A1"><v>05.0</v></c>--><o:row r="1"><o:c r="A1"><o:v>05.0</o:v></o:c><o:c r="B1"><o:f>SUM($A$1:A1)</o:f></o:c></o:row>\r\n</o:sheetData></o:worksheet>';
  const uncached = createWorkbook([
    {
      id: "s",
      name: "Order",
      cells: [
        { row: 0, column: 0, value: 5 },
        { row: 0, column: 1, value: { formula: "SUM($A$1:A1)" } },
      ],
    },
  ]).sheets[0];
  const result = preserveSheet(
    indexes,
    strToU8(text),
    strict,
    uncached,
    change,
  );
  expect(result.bytes).toEqual(strToU8(text.replace("<o:v>05.0", "<o:v>8")));
  expect(result).toMatchObject({ formulas: 1, caches: 0 });
});
describe("the physical worksheet must be completely understood", () => {
  it.each([
    ["attribute", '<row r="1"', '<row hidden="0" r="1"'],
    ["different cell", "05.0", "50"],
    ["edited address", "A1", "A2"],
    ["duplicate cell", cells, cells + cells],
    ["lost cell", cells, cells.slice(0, cells.indexOf('<c r="B1"'))],
    ["cell metadata", '<c r="A1"', '<c cm="1" r="A1"'],
    ["protected sheet", "</sheetData>", "</sheetData><sheetProtection/>"],
    ["cross-sheet dependency", "SUM($A$1:A1)", "Sales!B1"],
    ["non-numeric cache", '<c r="B1"', '<c t="str" r="B1"'],
    ["changed result", "</f><v>5", "</f><v>7"],
    [
      "saved result before formula",
      "<f>SUM($A$1:A1)</f><v>5</v>",
      "<v>5</v><f>SUM($A$1:A1)</f>",
    ],
    ["duplicate cache", "</f><v>5</v>", "</f><v>5</v><v>5</v>"],
    ["entity", "05.0", "&#53;"],
    ["comment", "05.0", "<!--x-->5"],
    ["CDATA", "05.0", "<![CDATA[5]]>"],
    ["marker", "<sheetData>", '<sheetData><marker xmlns="urn:other"/>'],
    [
      "promoted wrapper",
      cells,
      '<q:through xmlns:q="urn:other">' + cells + "</q:through>",
    ],
    ["other namespace", "<v>05.0", '<v xmlns="urn:other">05.0'],
    ["wrong dialect", namespace, transitional.sheetNS],
  ])("rejects a %s", (_what, from, to) => {
    expect(() =>
      preserveSheet(
        indexes,
        strToU8(original.replace(from, () => to)),
        strict,
        sheet(),
        change,
      ),
    ).toThrow(PreservationIssue);
  });
  it("refuses unsupported but matching formula source and missing edits", () => {
    const wrong = strToU8(original.replace("SUM($A$1:A1)", "INDIRECT(A1)"));
    expect(() =>
      preserveSheet(indexes, wrong, strict, sheet("INDIRECT(A1)"), change),
    ).toThrow(PreservationIssue);
    for (const edits of [
      new Map([["B1", 9]]),
      new Map([["A1", false]]),
      new Map([["C1", 7]]),
    ]) {
      expect(() =>
        preserveSheet(indexes, strToU8(original), strict, sheet(), edits),
      ).toThrow(PreservationIssue);
    }
  });
});
it("checks the physical Office row metrics and worksheet identifier before copying them", async () => {
  const archive = new Uint8Array(
    readFileSync(new URL("./fixtures/metadata-strict.xlsx", import.meta.url)),
  );
  const source = (await decodeXlsx(archive)).workbook.sheets[0];
  const xml = strFromU8(unzipSync(archive)["xl/worksheets/sheet1.xml"]);
  const qty = new Map([["B1", 8]]);
  expect(preserveSheet(indexes, strToU8(xml), strict, source, qty).caches).toBe(
    1,
  );
  for (const [from, to] of [
    ['dyDescent="0.25"', 'dyDescent="NaN"'],
    ['dyDescent="0.25"', 'dyDescent="-10"'],
    ["{00000000-0000-4000-8000-000000000003}", "invalid"],
    ['mc:Ignorable="ac xr"', 'mc:Ignorable="xr"'],
    ["xr:uid=", "xr:unknown="],
  ]) {
    const variant = xml.replace(from, to);
    expect(variant).not.toEqual(xml);
    expect(() =>
      preserveSheet(indexes, strToU8(variant), strict, source, qty),
    ).toThrow(PreservationIssue);
  }
});
it.each(["0x1", "1e0", "1.0000000000000001"])(
  "refuses a non-decimal row %s before matching positions",
  (row) => {
    const xml = original.replace('row r="1"', 'row r="' + row + '"');
    expect(() =>
      preserveSheet(indexes, strToU8(xml), strict, sheet(), change),
    ).toThrow(PreservationIssue);
  },
);
it("resolves ignorable prefixes according to XML whitespace", async () => {
  const archive = new Uint8Array(
    readFileSync(new URL("./fixtures/metadata-strict.xlsx", import.meta.url)),
  );
  const source = (await decodeXlsx(archive)).workbook.sheets[0];
  const xml = strFromU8(unzipSync(archive)["xl/worksheets/sheet1.xml"]);
  const renamed = xml
    .replaceAll("ac:", "\ufeffac:")
    .replace("xmlns:ac=", "xmlns:\ufeffac=")
    .replace('"ac xr"', '"\ufeffac xr"');
  const qty = new Map([["B1", 8]]);
  expect(
    preserveSheet(indexes, strToU8(renamed), strict, source, qty).caches,
  ).toBe(1);
  const unknown = xml
    .replace(
      'mc:Ignorable="ac xr"',
      'xmlns:\ufeffac="urn:other" mc:Ignorable="\ufeffac xr"',
    )
    .replaceAll(' ac:dyDescent="0.25"', "");
  expect(() =>
    preserveSheet(indexes, strToU8(unknown), strict, source, qty),
  ).toThrow(PreservationIssue);
});
it.each([
  ['s="1"', 's="65535"'],
  ['t="s"><v>0', 't="s"><v>2'],
])("refuses a dangling index from %s", async (a, b) => {
  const archive = new Uint8Array(
    readFileSync(new URL("./fixtures/dialect-strict.xlsx", import.meta.url)),
  );
  const source = (await decodeXlsx(archive)).workbook.sheets[0];
  const xml = strFromU8(unzipSync(archive)["xl/worksheets/sheet1.xml"]);
  const bad = xml.replace(a, b);
  expect(xml).not.toBe(bad);
  expect(() =>
    preserveSheet(indexes, strToU8(bad), strict, source, new Map([["B1", 8]])),
  ).toThrow(PreservationIssue);
});

it("refuses an inline span whose decoded text disagrees with the source", () => {
  const bytes = strToU8(
    '<worksheet xmlns="' +
      namespace +
      '"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Tea</t></is></c></row></sheetData></worksheet>',
  );
  const source = createWorkbook([
    { id: "s", name: "Order", cells: [{ row: 0, column: 0, value: "Coffee" }] },
  ]);
  expect(() =>
    preserveSheet(
      indexes,
      bytes,
      strict,
      source.sheets[0],
      new Map([["A1", "Milk"]]),
    ),
  ).toThrow(PreservationIssue);
});

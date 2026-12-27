import { expect, it } from "vitest";
import { readFileSync } from "node:fs";
import { unzipSync, zipSync, strFromU8, strToU8 } from "fflate";
import { checkWriterDialect } from "./writer-contract.js";

const input = readFileSync(
  new URL("./fixtures/dialect-strict.xlsx", import.meta.url),
);
it("accepts the independently authored pair and rejects the opposite profile", () => {
  expect(() => checkWriterDialect(input, "strict")).not.toThrow();
  expect(() => checkWriterDialect(input, "transitional")).toThrow();
  expect(() =>
    checkWriterDialect(
      readFileSync(
        new URL("./fixtures/dialect-transitional.xlsx", import.meta.url),
      ),
      "transitional",
    ),
  ).not.toThrow();
});
it.each([
  [
    "[Content_Types].xml",
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
    "",
  ],
  ["[Content_Types].xml", 'Extension="rels"', 'Extension="xml"'],
  [
    "[Content_Types].xml",
    "application/vnd.openxmlformats-package.relationships+xml",
    "application/xml",
  ],
  [
    "[Content_Types].xml",
    "</Types>",
    '<Override PartName="/_rels/.rels" ContentType="application/xml"/></Types>',
  ],
  [
    "[Content_Types].xml",
    "</Types>",
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/></Types>',
  ],
  [
    "[Content_Types].xml",
    "</Types>",
    '<Override PartName="missing" ContentType="application/xml"/></Types>',
  ],
  [
    "xl/_rels/workbook.xml.rels",
    'Target="styles.xml"',
    'Target="../../xl/styles.xml"',
  ],
  ["xl/_rels/workbook.xml.rels", 'Id="formats"', ""],
  ["xl/_rels/workbook.xml.rels", 'Id="formats"', 'Id="formats" TargetMode=""'],

  [
    "xl/workbook.xml",
    "http://purl.oclc.org/ooxml/officeDocument/relationships",
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
  ],
  [
    "xl/styles.xml",
    "http://purl.oclc.org/ooxml/spreadsheetml/main",
    "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
  ],
  [
    "xl/_rels/workbook.xml.rels",
    "http://purl.oclc.org/ooxml/officeDocument/relationships/worksheet",
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet",
  ],
  [
    "_rels/.rels",
    "http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument",
    "urn:unknown/officeDocument",
  ],
  ["xl/workbook.xml", 'conformance="strict"', 'conformance="transitional"'],
  ["xl/workbook.xml", 'conformance="strict"', ""],
  ["xl/workbook.xml", 'via:id="first"', 'id="first"'],
  ["xl/_rels/workbook.xml.rels", 'Target="styles.xml"', 'Target="missing.xml"'],
  [
    "[Content_Types].xml",
    "spreadsheetml.styles+xml",
    "spreadsheetml.table+xml",
  ],
])(
  "detects one mismatched declaration in %s replacing %s",
  (name, old, change) => {
    const files = unzipSync(input);
    const xml = strFromU8(files[name]);
    expect(xml).toContain(old);
    files[name] = strToU8(xml.replace(old, change));
    expect(() => checkWriterDialect(zipSync(files), "strict")).toThrow();
  },
);

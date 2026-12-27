import { readFileSync } from "node:fs";
import { strFromU8, strToU8, unzipSync } from "fflate";
import { expect, it } from "vitest";
import { strict, transitional } from "./src/vocabulary.js";
import { preserveBook } from "./src/preserve-book.js";
import { PreservationIssue } from "./src/preserve-xml.js";

const flag = '<calcPr fullCalcOnLoad="1"/>';
function read(name: string) {
  return unzipSync(
    new Uint8Array(
      readFileSync(new URL("./fixtures/" + name + ".xlsx", import.meta.url)),
    ),
  )["xl/workbook.xml"];
}
for (const profile of [strict, transitional])
  for (const kind of ["dialect", "metadata"]) {
    it(
      "inserts a calculation request after sheets in " +
        kind +
        " " +
        profile.dialect,
      () => {
        const bytes = read(kind + "-" + profile.dialect);
        const item = preserveBook(bytes, profile, true);
        const xml = strFromU8(item.bytes);
        expect(xml).toBe(
          strFromU8(bytes).replace("</sheets>", "</sheets>" + flag),
        );
        expect(item).toMatchObject({
          sheets: ["first"],
          location: kind === "metadata",
          identifiers: kind === "metadata",
        });
        expect(strToU8(xml.replace(flag, ""))).toEqual(bytes);
        expect(preserveBook(bytes, profile, false).bytes).toBe(bytes);
      },
    );
  }
const sample = strFromU8(read("dialect-strict"));
const afterSheets = (xml: string) =>
  sample.replace("</sheets>", "</sheets>" + xml);
it.each([
  ['<calcPr calcId="17"/>', '<calcPr calcId="17" fullCalcOnLoad="1"/>'],
  [
    `<calcPr calcMode='auto' fullCalcOnLoad = 'false' />`,
    `<calcPr calcMode='auto' fullCalcOnLoad = '1' />`,
  ],
  [
    '<calcPr fullCalcOnLoad="0" calcId="8"></calcPr>',
    '<calcPr fullCalcOnLoad="1" calcId="8"></calcPr>',
  ],
  ["<calcPr></calcPr>", '<calcPr fullCalcOnLoad="1"></calcPr>'],
  [flag, flag],
  ['<calcPr fullCalcOnLoad="true"/>', '<calcPr fullCalcOnLoad="true"/>'],
])("only changes the requested property in %s", (from, to) => {
  const original = strToU8(afterSheets(from));
  expect(preserveBook(original, strict, true).bytes).toEqual(
    strToU8(afterSheets(to)),
  );
  expect(preserveBook(original, strict, false).bytes).toBe(original);
});
it("uses the workbook prefix when a sheet prefix is out of scope", () => {
  const xml = `<s:workbook xmlns:s="${strict.sheetNS}" xmlns:r="${strict.relNS}" conformance="strict"><z:sheets xmlns:z="${strict.sheetNS}"><z:sheet name="Or" sheetId="1" r:id="w"/></z:sheets></s:workbook>`;
  expect(strFromU8(preserveBook(strToU8(xml), strict, true).bytes)).toBe(
    xml.replace("</z:sheets>", '</z:sheets><s:calcPr fullCalcOnLoad="1"/>'),
  );
});
it.each([
  '<calcPr calcMode="manual"/>',
  '<calcPr refMode="R1C1"/>',
  '<calcPr iterate="1"/>',
  '<calcPr fullCalcOnLoad="yes"/>',
  '<calcPr calcId="-1"/>',
  "<calcPr/><calcPr/>",
  "<workbookProtection/>",
  "<definedNames/>",
  '<extLst><ext uri="unknown"/></extLst>',
  '<calcPr xmlns="urn:other"/>',
  "<bookViews/>",
  "<sheets/>",
  "<calcPr><future/></calcPr>",
])("does not copy unsupported workbook settings %s", (settings) => {
  expect(() =>
    preserveBook(strToU8(afterSheets(settings)), strict, true),
  ).toThrow(PreservationIssue);
});
it("refuses private metadata outside the reviewed shapes", () => {
  const text = strFromU8(read("metadata-strict"));
  for (const [a, b] of [
    ['Requires="x15"', 'Requires="xr"'],
    ["</mc:Choice>", "</mc:Choice><mc:Fallback/>"],
    ["revisionPtr revIDLastSave", "revisionPtr something"],
    ['LastSave="0"', 'LastSave="invalid"'],
    ["microsoft.com:RD", "unknown"],
    ["B58B0392", "15595381"],
    ["<bookViews>", '<bookViews><workbookView hidden="1"/>'],
    ["<sheets>", "<calcPr/><sheets>"],
  ]) {
    const variant = text.replace(a, b);
    expect(variant).not.toBe(text);
    expect(() => preserveBook(strToU8(variant), strict, true)).toThrow(
      PreservationIssue,
    );
  }
});
for (const profile of [strict, transitional]) {
  const text = strFromU8(read("dialect-" + profile.dialect));
  const prefix = profile === strict ? "via" : "r";
  const second = (id: string) =>
    text.replace(
      "</sheets>",
      '<sheet name="A" sheetId="' +
        id +
        '" ' +
        prefix +
        ':id="extra"/></sheets>',
    );
  it(
    "requires distinct, Office-compatible " +
      profile.dialect +
      " sheet identifiers",
    () => {
      expect(
        preserveBook(strToU8(second("65534")), profile, true).sheets,
      ).toEqual(["first", "extra"]);
      for (const copy of [
        second("01"),
        second("65535"),
        text.replace('id="first"', 'id="' + "x".repeat(256) + '"'),
      ]) {
        expect(() => preserveBook(strToU8(copy), profile, true)).toThrow(
          PreservationIssue,
        );
      }
    },
  );
  it(
    "refuses an unrecognized " + profile.dialect + " date compatibility option",
    () => {
      const variant = text.replace(
        "<sheets>",
        '<workbookPr dateCompatibility="1"/><sheets>',
      );
      expect(() => preserveBook(strToU8(variant), profile, true)).toThrow(
        PreservationIssue,
      );
    },
  );
}

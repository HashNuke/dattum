import { readFileSync } from "node:fs";
import { strFromU8, strToU8, unzipSync } from "fflate";
import { expect, it } from "vitest";
import { createWorkbook } from "@dattum/core";
import { encodeXlsx } from "./src/export.js";
import { strict, transitional } from "./src/vocabulary.js";
import { PreservationIssue } from "./src/preserve-xml.js";
import { styleCount, stringCount } from "./src/preserve-indexes.js";

const parts = (profile: string) =>
  unzipSync(
    new Uint8Array(
      readFileSync(
        new URL("./fixtures/metadata-" + profile + ".xlsx", import.meta.url),
      ),
    ),
  );
for (const profile of [strict, transitional]) {
  it(
    "counts the physical " +
      profile.dialect +
      " indexes, including optional Office annotations",
    () => {
      const files = parts(profile.dialect);
      expect(styleCount(files["xl/styles.xml"], profile)).toBe(2);
      expect(stringCount(files["xl/sharedStrings.xml"], profile)).toBe(1);
    },
  );
  it("admits a simple Dattum-authored format in " + profile.dialect, () => {
    const book = createWorkbook(
      [
        {
          id: "s",
          name: "Sales",
          cells: [{ row: 0, column: 0, value: 0.125 }],
        },
      ],
      1900,
      [{ sheetId: "s", row: 0, column: 0, rows: 1, columns: 1, code: "0.00%" }],
    );
    const files = unzipSync(
      encodeXlsx(book, "formatted", undefined, profile.dialect),
    );
    expect(styleCount(files["xl/styles.xml"], profile)).toBe(2);
  });
}
const xml = strFromU8(parts("strict")["xl/styles.xml"]);
it.each([
  ['<cellXfs count="2"', '<cellXfs count="1"'],
  ['<fonts count="1"', '<fonts count="2"'],
  ['<fonts count="1"', '<fonts count="0x1"'],
  ['fillId="0"', 'fillId="2"'],
  ['borderId="0"', 'borderId="1"'],
  ['fontId="0"', 'fontId="10"'],
  ['numFmtId="10"', 'numFmtId="164"'],
  ['xfId="0"', 'xfId="1"'],
  ["<cellStyles", "<dxfs/><cellStyles"],
  ['cellXfs count="2"', 'cellXfs count="2" future="1"'],
  ["<font>", "<font><future/>"],
  ['patternType="none"', 'patternType="unknown"'],
  ["<borders", "<fonts/><borders"],
  ['knownFonts="1"', 'knownFonts="unknown"'],
  ["<x14:slicerStyles", "<x14:unknown"],
  ["</extLst>", '<ext uri="unreviewed"/></extLst>'],
  ["defaultTimelineStyle=", "defaultSlicerStyle="],
])("refuses an unreviewed style or dangling index at %s", (from, to) => {
  const changed = xml.replace(from, to);
  expect(changed).not.toBe(xml);
  expect(() => styleCount(strToU8(changed), strict)).toThrow(PreservationIssue);
});
it("counts literal shared strings independently of usage, whitespace or escape spelling", () => {
  const text =
    '<sst xmlns="' +
    strict.sheetNS +
    '" count="5" uniqueCount="2"><si><t xml:space="preserve"> ☕ &amp; ☕ </t></si><si><t>!</t></si></sst>';
  expect(stringCount(strToU8(text), strict)).toBe(2);
  for (const variant of [
    text.replace('uniqueCount="2"', 'uniqueCount="3"'),
    text.replace('count="5"', 'count="1"'),
    text.replace("<t>!</t>", "<r><t>!</t></r>"),
    text.replace("<t>!</t>", "<t>!</t><t>?</t>"),
    text.replace("<t>!</t>", ""),
    text.replace('xml:space="preserve"', 'xml:lang="en"'),
    text.replace("</sst>", "<extLst/></sst>"),
  ]) {
    expect(() => stringCount(strToU8(variant), strict)).toThrow(
      PreservationIssue,
    );
  }
});
it("retains a supported authored font, color, alignment and border without interpreting them as values", () => {
  const area = { sheetId: "s", row: 0, column: 0, rows: 1, columns: 1 };
  const value = createWorkbook(
    [{ id: "s", name: "Sales", cells: [{ row: 0, column: 0, value: 0.125 }] }],
    1900,
    [
      {
        ...area,
        appearance: {
          bold: true,
          color: "#123456",
          fill: "#fedcba",
          align: "center",
          wrap: true,
          border: "#abcdef",
        },
      },
    ],
  );
  for (const profile of [strict, transitional]) {
    const styles = unzipSync(
      encodeXlsx(value, "formatted", undefined, profile.dialect),
    )["xl/styles.xml"];
    expect(styleCount(styles, profile)).toBe(2);
    expect(() =>
      styleCount(
        strToU8(strFromU8(styles).replace('rgb="FF123456"', 'rgb="bad"')),
        profile,
      ),
    ).toThrow(PreservationIssue);
  }
});
for (const profile of [strict, transitional]) {
  const original = strFromU8(parts(profile.dialect)["xl/styles.xml"]);
  const alignment = '<alignment horizontal="left" wrapText="1"/>';
  const normal = '<cellStyle name="Normal" xfId="0" builtinId="0"/>';
  it.each([
    ["<font>", "<font><b/><b/>"],
    ["<font>", '<font><name val="Too early"/>'],
    ['val="Calibri"', 'val="' + "A".repeat(32) + '"'],
    ['val="11"', 'val="409.56"'],
    ['val="11"', 'val="0.5"'],
    ["<fill>", '<fill><patternFill patternType="none"/>'],
    ["<border/>", "<border><top/><top/></border>"],
    ["<border/>", "<border><bottom/><top/></border>"],
    [
      "<border/>",
      '<border><top><color rgb="FFFF0000"/><color rgb="FF000000"/></top></border>',
    ],
    [
      'applyNumberFormat="1"/>',
      'applyNumberFormat="1">' +
        alignment +
        alignment.replace("left", "right") +
        "</xf>",
    ],
    [
      '<cellStyles count="1">' + normal,
      '<cellStyles count="2">' + normal + normal,
    ],
    ['<cellStyleXfs count="1">', '<cellStyleXfs count="2"><xf/>'],
  ])(
    "rejects ambiguous or unsupported " +
      profile.dialect +
      " children %s to %s",
    (from, to) => {
      const changed = original.replace(from, to);
      expect(changed).not.toBe(original);
      expect(() => styleCount(strToU8(changed), profile)).toThrow(
        PreservationIssue,
      );
    },
  );
  it("applies the Office custom format limit to " + profile.dialect, () => {
    const source = (n: number) =>
      strToU8(
        original.replace(
          "<fonts",
          "<numFmts>" +
            Array.from(
              { length: n },
              (_, i) =>
                '<numFmt numFmtId="' + (i + 164) + '" formatCode="0.0%"/>',
            ).join("") +
            "</numFmts><fonts",
        ),
      );
    expect(styleCount(source(206), profile)).toBe(2);
    expect(() => styleCount(source(207), profile)).toThrow(PreservationIssue);
  });
  it.each([
    'count="1"',
    'uniqueCount="1"',
    'count="2147483648" uniqueCount="1"',
  ])(
    "rejects incomplete or out-of-range " +
      profile.dialect +
      " string counters %s",
    (attributes) => {
      const s = strToU8(
        '<sst xmlns="' +
          profile.sheetNS +
          '" ' +
          attributes +
          "><si><t>x</t></si></sst>",
      );
      expect(() => stringCount(s, profile)).toThrow(PreservationIssue);
    },
  );
}

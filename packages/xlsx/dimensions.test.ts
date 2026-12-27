import { readFileSync } from "node:fs";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { readStoredCell } from "@dattum/core";
import { expect, it } from "vitest";
import { decodeXlsx } from "./src/import.js";

const fixture = (name: string) =>
  new Uint8Array(
    readFileSync(new URL("./fixtures/" + name + ".xlsx", import.meta.url)),
  );
const dim = (ref: string) => '<dimension ref="' + ref + '"/>';
const cells = (content: string) => "<sheetData>" + content + "</sheetData>";
const late = '<row r="9"><c r="F9"><v>42</v></c></row>';
const valid = (ref: string) => ({ status: "valid", ref });
const outside = (address: string, kind = "content") => ({ address, kind });

async function read(xml: string, attributes = "") {
  const parts = unzipSync(fixture("dimensions-strict"));
  const path = "xl/worksheets/sheet2.xml";
  const opening = strFromU8(parts[path]).split(">")[0];
  parts[path] = strToU8(opening + attributes + ">" + xml + "</worksheet>");
  return decodeXlsx(zipSync(parts, { mtime: new Date(2000, 0, 1) }));
}

it.each(["strict", "transitional"])(
  "keeps the first real content outside a stale %s range",
  async (dialect) => {
    const result = await decodeXlsx(fixture("dimensions-" + dialect));
    expect(result.activeSheetId).toBe("19");
    expect(result.sheetDimensions).toEqual([
      { sheetId: "74", declaration: valid("A1:E3"), cellRecords: "A1:E3" },
      {
        sheetId: "19",
        declaration: valid("A1"),
        cellRecords: "A1:F9",
        outside: outside("F9"),
      },
    ]);
    const reports = result.sheetDimensions!;
    expect(Object.isFrozen(reports)).toBe(true);
    for (const entry of reports) {
      expect(Object.isFrozen(entry)).toBe(true);
      expect(Object.isFrozen(entry.declaration)).toBe(true);
    }
    expect(Object.isFrozen(reports[1].outside)).toBe(true);
    expect(
      readStoredCell(result.workbook.sheets[1], { row: 8, column: 5 }),
    ).toBe("Water");
    expect(result.workbook).not.toHaveProperty("sheetDimensions");
  },
);

it.each([
  ["calc-row", ["A2:E4"]],
  ["calc-column", ["A1:B4"]],
  ["calc-pivot", ["A1:E5", "A1:D5"]],
  ["typed-calc", ["A1:D2", null]],
  ["hidden-calc", ["A1:C2", "A1:C2", "A1:C2"]],
] as const)(
  "reads independent worksheet bounds from %s",
  async (name, ranges) => {
    const result = await decodeXlsx(fixture(name), true);
    expect(result.sheetDimensions).toEqual(
      ranges.map((ref, i) => ({
        sheetId: result.workbook.sheets[i].id,
        declaration: valid(ref ?? "A1"),
        cellRecords: ref,
      })),
    );
  },
);

it("reports sparse bounds independently of any real outside record", async () => {
  const rows =
    '<row r="2"><c r="F2"/></row><row r="9"><c r="B9"><f>4+5</f></c></row>';
  const { sheetDimensions } = await read(dim("A1") + cells(rows));
  expect(sheetDimensions?.[1]).toEqual({
    sheetId: "19",
    declaration: valid("A1"),
    cellRecords: "B2:F9",
    outside: outside("B9"),
  });
});

it("distinguishes physical blanks from unrecorded cells", async () => {
  const { sheetDimensions } = await read(
    dim("A1") +
      cells('<row r="2"><c r="F2" s="1"/></row><row r="9"><c r="B9"/></row>'),
  );
  expect(sheetDimensions?.[1]).toEqual({
    sheetId: "19",
    declaration: valid("A1"),
    cellRecords: "B2:F9",
    outside: outside("F2", "blank"),
  });
});

it("counts a present inline string and preserves the first content witness", async () => {
  const { sheetDimensions } = await read(
    dim("B9") +
      cells(
        '<row r="2"><c r="F2" t="inlineStr"><is><t>Tea</t></is></c></row>' +
          late,
      ),
  );
  expect(sheetDimensions?.[1]).toEqual({
    sheetId: "19",
    declaration: valid("B9"),
    cellRecords: "F2:F9",
    outside: outside("F2"),
  });
});

it.each([
  ["<sheetData/>", { status: "absent" }, null],
  [cells(late), { status: "absent" }, "F9"],
  [dim("A1") + "<sheetData/>", valid("A1"), null],
  [dim("F9:F9") + cells(late), valid("F9"), "F9"],
  [dim("A1:XFD1048576") + cells(late), valid("A1:XFD1048576"), "F9"],
  [
    dim("XFD1048576") +
      cells('<row r="1048576"><c r="XFD1048576"><v>0</v></c></row>'),
    valid("XFD1048576"),
    "XFD1048576",
  ],
  ["<sheetPr/>" + dim("F9") + cells(late), valid("F9"), "F9"],
] as const)(
  "keeps declarations separate from record bounds for %s",
  async (xml, declaration, cellRecords) => {
    const { sheetDimensions } = await read(xml);
    expect(sheetDimensions?.[1]).toStrictEqual({
      sheetId: "19",
      declaration,
      cellRecords,
    });
  },
);

it.each([
  "",
  "b2",
  "$B$2",
  "A0",
  "B2:A1",
  "A2:B1",
  "C1:B1",
  "A1:B2:C3",
  "A:A",
  "1:3",
  "B00",
  "B01",
  "A1 ",
  " A1",
  "6",
  "XFE1",
  "A1048577",
  "PrivateName!A1",
  "A1\n",
  "T".repeat(25),
])(
  "does not echo an unsupported ref %j or truncate valid records",
  async (ref) => {
    const result = await read(dim(ref) + cells(late));
    expect(result.sheetDimensions?.[1]).toEqual({
      sheetId: "19",
      declaration: { status: "invalid", reason: "malformed" },
      cellRecords: "F9",
    });
    expect(
      readStoredCell(result.workbook.sheets[1], { row: 8, column: 5 }),
    ).toBe(42);
    expect(JSON.stringify(result.warnings)).not.toContain("PrivateName");
  },
);

it.each([
  ['<dimension ref="A1">&#xFEFF;</dimension>' + cells(late), "malformed"],
  ['<dimension ref="A1">&#xA0;</dimension>' + cells(late), "malformed"],
  ["<dimension/>" + cells(late), "malformed"],
  ['<dimension ref="A1"><child/></dimension>' + cells(late), "malformed"],
  ['<dimension ref="A1">Private</dimension>' + cells(late), "malformed"],
  [dim("A1") + cells(late) + dim("F9"), "duplicate"],
  ["<dimension/>" + dim("F9") + cells(late), "duplicate"],
  [cells(late) + dim("F9"), "misplaced"],
  ["<sheetViews/>" + dim("F9") + cells(late), "misplaced"],
  [
    '<sheetFormatPr defaultRowHeight="15"/>' + dim("F9") + cells(late),
    "misplaced",
  ],
] as const)(
  "declines a jump when metadata is unreliable in %s",
  async (xml, reason) => {
    const { sheetDimensions } = await read(xml);
    expect(sheetDimensions?.[1]).toStrictEqual({
      sheetId: "19",
      declaration: { status: "invalid", reason },
      cellRecords: "F9",
    });
  },
);

it("counts only effective direct worksheet children", async () => {
  const attributes =
    ' xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:u="urn:unknown" mc:Ignorable="u"';
  const xml =
    "<sheetPr>" +
    dim("D1") +
    '</sheetPr><u:dimension ref="E1"/><mc:AlternateContent><mc:Choice Requires="u">' +
    dim("B1") +
    "</mc:Choice><mc:Fallback>" +
    dim("F9") +
    "</mc:Fallback></mc:AlternateContent>";
  const { sheetDimensions } = await read(xml + cells(late), attributes);
  expect(sheetDimensions?.[1]).toStrictEqual({
    sheetId: "19",
    declaration: valid("F9"),
    cellRecords: "F9",
  });
});

it("still rejects a bad cell outside the declaration", async () => {
  await expect(
    read(dim("A1") + cells(late.replace("F9", "XFE9"))),
  ).rejects.toThrow();
  await expect(
    read(dim("A1") + cells(late.replace("</c>", ""))),
  ).rejects.toThrow();
});

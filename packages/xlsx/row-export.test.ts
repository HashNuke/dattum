import { it, expect } from "vitest";
import { strFromU8, unzipSync } from "fflate";
import {
  createWorkbook,
  numberFormatAt,
  storedCells,
  type FormatRange,
} from "@dattum/core";
import { encodeXlsx } from "./src/export.js";
import { decodeXlsx } from "./src/import.js";

const rows = { sheetId: "s", column: 0, columns: 16384, row: 2, rows: 50 };
const column = { sheetId: "s", column: 1, columns: 1, row: 0, rows: 1048576 };
function save(formats: FormatRange[]) {
  const source = createWorkbook(
    [
      {
        id: "s",
        name: "Sales",
        cells: [
          { row: 0, column: 0, value: "Sales" },
          { row: 3, column: 1, value: 0.125 },
          { row: 5, column: 2, value: 0.125 },
          { row: 99, column: 1, value: 0.125 },
        ],
      },
    ],
    1900,
    formats,
  );
  const bytes = encodeXlsx(source, "formatted");
  const files = unzipSync(bytes);
  return {
    bytes,
    source,
    xml: strFromU8(files["xl/worksheets/sheet1.xml"]),
    styles: strFromU8(files["xl/styles.xml"]),
  };
}
it("writes 50 default rows and the last row without expanding blank columns", async () => {
  const { bytes, xml } = save([
    { ...rows, code: "0.0%" },
    { ...rows, row: 1048575, rows: 1, code: "0.00" },
    { ...rows, row: 5, rows: 1, column: 2, columns: 1, code: "General" },
    { ...rows, row: 6, rows: 1, column: 2, columns: 1, code: "General" },
  ]);
  expect(xml.match(/<c /g)).toHaveLength(5);
  expect(xml.match(/customFormat="1"/g)).toHaveLength(51);
  expect(xml.length).toBeLessThan(4000);
  expect(xml).toContain('<c r="C6" s="0"><v>0.125</v></c>');
  expect(xml).toContain('<c r="C7" s="0"/>');
  expect(xml).toMatch(/<row r="1048576" s="\d+" customFormat="1"\/>/);
  const { workbook: b } = await decodeXlsx(bytes);
  expect([...storedCells(b.sheets[0])]).toHaveLength(4);
  expect(b.formats).toHaveLength(3);
  expect(
    numberFormatAt(b, { sheetId: b.sheets[0].id, row: 1048575, column: 16383 }),
  ).toBe("0.00");
});
it.each([true, false])(
  "retains patch order by layer through row and column intersections, row last %s",
  async (rowLast) => {
    const bands: FormatRange[] = [
      { ...column, code: "0.0%" },
      { ...rows, code: "0.00" },
    ];
    const { source, bytes, xml, styles } = save([
      { ...rows, row: 1, rows: 4, columns: 4, code: "0%" },
      ...(rowLast ? bands : bands.reverse()),
      { ...rows, appearance: { bold: true } },
      { ...column, appearance: { italic: true } },
      { ...rows, column: 1, columns: 1, row: 3, rows: 1, appearance: null },
      { ...rows, column: 1, columns: 1, row: 4, rows: 1, code: "General" },
    ]);
    const { workbook: b } = await decodeXlsx(bytes);
    for (const row of [0, 1, 2, 3, 4, 5, 51, 52, 99, 1048575])
      for (const col of [0, 1, 2, 3, 16383]) {
        expect(
          numberFormatAt(b, { sheetId: b.sheets[0].id, row, column: col }),
        ).toBe(numberFormatAt(source, { sheetId: "s", row, column: col }));
      }
    const xfs = styles
      .split("<cellXfs")[1]
      .split("</cellXfs>")[0]
      .match(/<xf [^>]+>/g)!;
    const xf = (ref: string) =>
      xfs[Number(xml.match(new RegExp('<c r="' + ref + '" s="(\\d+)"'))![1])];
    expect(xf("B4")).toContain('fontId="0"');
    expect(xf("B3")).toBe(xf("B6"));
    expect(xf("B3").match(/fontId="\d+"/)![0]).toBe(
      xf("B100").match(/fontId="\d+"/)![0],
    );
    expect(xf("B5")).toContain('numFmtId="0"');
    expect(xf("C6").match(/fontId="\d+"/)![0]).not.toBe(
      xf("B3").match(/fontId="\d+"/)![0],
    );
  },
);
it("keeps a General row over an older formatted column", async () => {
  const { bytes, xml } = save([
    { ...column, code: "0.0%" },
    { ...rows, code: "General" },
  ]);
  expect(xml).toContain('<row r="3" s="0" customFormat="1"/>');
  const { workbook: b } = await decodeXlsx(bytes);
  expect(
    numberFormatAt(b, { sheetId: b.sheets[0].id, row: 2, column: 1 }),
  ).toBe("General");
});
it("bounds cross-products of sparse defaults before enumerating intersections", () => {
  expect(() =>
    save([
      { ...rows, rows: 50000, code: "0.0%" },
      { ...column, columns: 12, code: "0.00" },
    ]),
  ).toThrow(/intersection/i);
});

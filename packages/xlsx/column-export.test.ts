import { it, expect } from "vitest";
import { strFromU8, unzipSync } from "fflate";
import {
  createWorkbook,
  createSpreadsheet,
  numberFormatAt,
  type Workbook,
} from "@dattum/core";
import { encodeXlsx } from "./src/export.js";
import { decodeXlsx } from "./src/import.js";
const rate = {
  sheetId: "s",
  column: 1,
  row: 0,
  columns: 3,
  rows: 1048576,
  code: "0.0%",
} as const;
const source = () =>
  createWorkbook([
    {
      id: "s",
      name: "Sales",
      cells: [
        { row: 0, column: 1, value: "Rate" },
        { row: 1, column: 1, value: 0.125 },
        { row: 2, column: 1, value: 0.125 },
        { row: 3, column: 1, value: "007" },
      ],
    },
  ]);
const parts = (book: Workbook) => {
  const bytes = encodeXlsx(book, "formatted"),
    files = unzipSync(bytes);
  return {
    bytes,
    xml: strFromU8(files["xl/worksheets/sheet1.xml"]),
    styles: strFromU8(files["xl/styles.xml"]),
  };
};
it("emits nonoverlapping width and column XF spans and explicitly styles stored cells and exceptions", async () => {
  const e = createSpreadsheet({ workbook: source() });
  e.applyFormats(0, [
    rate,
    { ...rate, column: 1, columns: 1, row: 2, rows: 1, code: "General" },
    { ...rate, row: 5, columns: 1, rows: 1, code: "General" },
    {
      sheetId: "s",
      row: 0,
      column: 1,
      rows: 1,
      columns: 1,
      appearance: { bold: true },
    },
  ]);
  e.applyLayout(1, [{ kind: "width", sheetId: "s", column: 1, pixels: 210 }]);
  const { bytes, xml, styles } = parts(e.getWorkbook());
  expect(xml.length).toBeLessThan(1600);
  expect(xml.match(/<c /g)).toHaveLength(5);
  const cols = xml.match(/<col [^>]+>/g) ?? [];
  expect(cols).toHaveLength(2);
  expect(cols[0]).toContain('min="2" max="2"');
  expect(cols[0]).toContain('width="30"');
  const id = cols[0].match(/style="(\d+)"/)?.[1];
  expect(Number(id)).toBeGreaterThan(0);
  expect(cols[1]).toContain('min="3" max="4"');
  expect(cols[1]).toContain('style="' + id + '"');
  const header = xml.match(/r="B1" s="(\d+)"/)?.[1];
  expect(header).toBeTruthy();
  expect(header).not.toBe(id);
  expect(styles).toContain("<b/>");
  expect(xml).toContain('r="B2" s="' + id + '"');
  expect(xml).toContain('r="B3" s="0"');
  expect(xml).toContain('r="B6" s="0"');
  const b = (await decodeXlsx(bytes)).workbook;
  for (const row of [0, 1, 2, 3, 4, 5, 1048575]) {
    const at = { sheetId: b.sheets[0].id, row, column: 1 };
    expect(numberFormatAt(b, at)).toBe(
      row === 2 || row === 5 ? "General" : "0.0%",
    );
  }
});
it("resolves interleaved layers and a newer full-height default on only part of a prior rectangle", async () => {
  const e = createSpreadsheet({ workbook: source() });
  e.applyFormats(0, [
    { ...rate, column: 0, columns: 3, rows: 4, code: "0.00" },
    {
      sheetId: "s",
      row: 0,
      column: 0,
      rows: 1048576,
      columns: 3,
      appearance: { italic: true },
    },
    rate,
    { ...rate, row: 0, columns: 1, rows: 2, code: "0%" },
    { sheetId: "s", row: 1, column: 1, rows: 1, columns: 1, appearance: null },
  ]);
  const { bytes, xml, styles } = parts(e.getWorkbook());
  expect(xml.length).toBeLessThan(2200);
  expect(styles).toContain("<i/>");
  const b = (await decodeXlsx(bytes)).workbook;
  for (const column of [0, 1, 2, 3])
    for (const row of [0, 1, 2, 3, 4, 1048575])
      expect(numberFormatAt(b, { column, row, sheetId: b.sheets[0].id })).toBe(
        numberFormatAt(e.getWorkbook(), { column, row, sheetId: "s" }),
      );
});
it("budgets emitted default spans and finite exceptions together", async () => {
  const build = (columns: number, split = false) => {
    const e = createSpreadsheet({ workbook: source() });
    e.applyFormats(0, [
      { ...rate, columns },
      { ...rate, columns, row: 2, rows: 1, code: "General" },
    ]);
    if (split)
      e.applyLayout(1, [
        { sheetId: "s", column: 1, kind: "width", pixels: 100 },
      ]);
    return parts(e.getWorkbook()).bytes;
  };
  const edge = await decodeXlsx(build(1023));
  expect(edge.workbook.formats).toHaveLength(1024);
  expect(() => build(1024)).toThrow(/run limit/);
  expect(() => build(1023, true)).toThrow(/run limit/);
});

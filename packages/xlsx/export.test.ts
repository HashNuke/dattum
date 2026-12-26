import { it, expect } from "vitest";
import { readFileSync } from "node:fs";
import { unzipSync, strFromU8 } from "fflate";
import {
  createWorkbook,
  storedCells,
  createSpreadsheet,
  readStoredCell,
} from "@dattam/core";
import { decodeXlsx } from "./src/import.js";
import { encodeXlsx } from "./src/export.js";

it("writes typed edited sheets, sparse positions and safe formula sources without stale caches", async () => {
  const original = new Uint8Array(
    readFileSync(new URL("./fixtures/stock.xlsx", import.meta.url)),
  );
  const { workbook } = await decodeXlsx(original);
  const editor = createSpreadsheet({ workbook });
  editor.apply(0, [
    { sheetId: "1", row: 0, column: 0, value: "  Tea & <milk> 🎉\r\n" },
    { sheetId: "2", row: 1, column: 1, value: 8 },
  ]);
  const bytes = encodeXlsx(editor.getWorkbook());
  const files = unzipSync(bytes);
  expect(strFromU8(files["xl/worksheets/sheet1.xml"])).toContain(
    "<is><t>  Tea &amp;",
  );
  expect(strFromU8(files["xl/worksheets/sheet2.xml"])).toContain(
    "<f>B2*2</f></c>",
  );
  expect(strFromU8(files["xl/workbook.xml"])).toContain('fullCalcOnLoad="1"');
  const reopened = await decodeXlsx(bytes);
  expect(
    [...storedCells(reopened.workbook.sheets[0])].map((c) => c.value),
  ).toEqual([
    "  Tea & <milk> 🎉\r\n",
    0,
    false,
    "=text",
    "007",
    "",
    { error: "#N/A" },
  ]);
  expect(
    [...storedCells(reopened.workbook.sheets[1])].map((c) => c.value),
  ).toEqual([8, { formula: "B2*2" }, { formula: "B2+1" }]);
  expect(reopened.workbook.sheets[2].rows).toBe(0);
});
it("preserves literal escape sequences, sheet names, 1904 and sparse maximum coordinates", async () => {
  const pos = { row: 1048575, column: 16383 };
  const workbook = createWorkbook(
    [{ id: "s", name: 'Tea & "milk"', cells: [{ ...pos, value: "_x0041_" }] }],
    1904,
  );
  const { workbook: reopened } = await decodeXlsx(encodeXlsx(workbook));
  expect(reopened.dateSystem).toBe(1904);
  expect(reopened.sheets[0].name).toBe('Tea & "milk"');
  expect(readStoredCell(reopened.sheets[0], pos)).toBe("_x0041_");
});
it("blocks unsafe or unrepresentable data instead of flattening or truncating", () => {
  for (const value of [
    { formula: "WEBSERVICE(A1)" },
    { formula: "[1]Sales!A1" },
    { formula: "SomeName+1" },
    { formula: "A1+" },
    "x".repeat(32768),
    "\ud800",
  ]) {
    const book = createWorkbook([
      { id: "s", name: "S", cells: [{ row: 0, column: 0, value }] },
    ]);
    expect(() => encodeXlsx(book)).toThrow();
  }
});
it("checks the logical string length after OOXML escape decoding", async () => {
  const cell = { row: 0, column: 0, value: "_x0041_".repeat(3000) };
  const book = createWorkbook([{ id: "s", name: "Test", cells: [cell] }]);
  const copy = await decodeXlsx(encodeXlsx(book));
  expect(readStoredCell(copy.workbook.sheets[0], cell)).toBe(cell.value);
});

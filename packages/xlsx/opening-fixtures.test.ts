import { readFileSync } from "node:fs";
import { strFromU8, unzipSync } from "fflate";
import { readStoredCell } from "@dattum/core";
import { expect, it } from "vitest";
import { decodeXlsx } from "./src/import.js";

it.each(["strict", "transitional"])(
  "distinguishes position from ID, relationship order and leftmost tab in %s",
  async (dialect) => {
    const bytes = new Uint8Array(
      readFileSync(
        new URL("./fixtures/opening-" + dialect + ".xlsx", import.meta.url),
      ),
    );
    const parts = unzipSync(bytes);
    const book = strFromU8(parts["xl/workbook.xml"]);
    const links = strFromU8(parts["xl/_rels/workbook.xml.rels"]);
    expect(book).toContain('<workbookView firstSheet="0" activeTab="1"/>');
    expect(book).toMatch(
      /name="Orders" sheetId="74".+name="Catalog" sheetId="19"/,
    );
    expect(links).toMatch(/Id="other"[\s\S]+Id="first"/);
    expect(strFromU8(parts["xl/worksheets/sheet1.xml"])).not.toContain(
      "tabSelected",
    );
    expect(strFromU8(parts["xl/worksheets/sheet2.xml"])).toContain(
      '<sheetView workbookViewId="0" tabSelected="1"/>',
    );
    const imported = await decodeXlsx(bytes);
    expect(imported.dialect).toBe(dialect);
    expect(
      imported.workbook.sheets.map((s) => [
        s.id,
        s.name,
        readStoredCell(s, { row: 0, column: 0 }),
      ]),
    ).toEqual([
      ["74", "Orders", "Coffee"],
      ["19", "Catalog", "Cocoa"],
    ]);
    expect(imported.blocked).toEqual([]);
  },
);

it("records the active sheet in the Calc-produced control", async () => {
  const bytes = new Uint8Array(
    readFileSync(new URL("./fixtures/opening-calc.xlsx", import.meta.url)),
  );
  const parts = unzipSync(bytes);
  expect(strFromU8(parts["xl/workbook.xml"])).toMatch(
    /<workbookView [^>]*activeTab="1"/,
  );
  const imported = await decodeXlsx(bytes);
  expect(imported.dialect).toBe("transitional");
  expect(
    imported.workbook.sheets.map((s) => [
      s.name,
      readStoredCell(s, { row: 0, column: 0 }),
    ]),
  ).toEqual([
    ["Orders", "Coffee"],
    ["Catalog", "Cocoa"],
  ]);
});

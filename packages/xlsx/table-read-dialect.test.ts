import { expect, it } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import {
  createSpreadsheet,
  createTableSource,
  readStoredCell,
} from "@dattam/core";
import { tableSample } from "./table-sample.js";
import { encodeXlsx } from "./src/export.js";
import { decodeXlsx } from "./src/import.js";
import { exportXlsx } from "./src/index.js";

const table = "xl/tables/table1.xml";
const sheet = "xl/worksheets/sheet1.xml";
const rels = "xl/worksheets/_rels/sheet1.xml.rels";
for (const dialect of ["strict", "transitional"] as const) {
  const input = encodeXlsx(tableSample(), "formatted", undefined, dialect);
  function mutate(file: string, old: string, change: string) {
    const files = unzipSync(input);
    const xml = strFromU8(files[file]);
    expect(xml).toContain(old);
    files[file] = strToU8(xml.replace(old, change));
    return decodeXlsx(zipSync(files, { mtime: Date.now() }));
  }
  it(
    "binds two " +
      dialect +
      " tables by owner at revision zero and keeps both downloads blocked",
    async () => {
      const { workbook, observedParts, blocked, warnings } =
        await decodeXlsx(input);
      expect(workbook.revision).toBe(0);
      expect(
        workbook.tables?.map((t) => [
          t.name,
          t.sheetId,
          t.column,
          t.row,
          t.columns,
          t.rows,
        ]),
      ).toEqual([
        ["SalesData", "1", 1, 3, 3, 3],
        ["Inventory", "2", 0, 0, 2, 3],
      ]);
      expect(
        observedParts
          .filter((p) => p.type.endsWith("/table"))
          .map((p) => [p.owner, p.path]),
      ).toEqual([
        [sheet, table],
        ["xl/worksheets/sheet2.xml", "xl/tables/table2.xml"],
      ]);
      expect(warnings.join()).not.toContain("Only worksheet values");
      const source = createTableSource(
        createSpreadsheet({ workbook }),
        "SalesData",
      );
      try {
        expect(source.sum("SalesData[Amount]")).toBe(22.5);
        expect(source.binding().rows).toBe(2);
      } finally {
        source.dispose();
      }
      expect(blocked.join()).toContain("Imported tables");
      for (const target of ["strict", "transitional"] as const)
        await expect(
          exportXlsx(workbook, { mode: "data-only", dialect: target, blocked }),
        ).rejects.toMatchObject({ code: "invalid" });
    },
  );
  const ns =
    dialect === "strict"
      ? "http://purl.oclc.org/ooxml/"
      : "http://schemas.openxmlformats.org/";
  const alt =
    dialect === "strict"
      ? "http://schemas.openxmlformats.org/"
      : "http://purl.oclc.org/ooxml/";
  const prefix = (base: string) =>
    base +
    "officeDocument/" +
    (base === "http://schemas.openxmlformats.org/" ? "2006/" : "") +
    "relationships";
  const sheetNS = (base: string) =>
    base +
    "spreadsheetml/" +
    (base === "http://schemas.openxmlformats.org/" ? "2006/" : "") +
    "main";
  it.each([
    [table, sheetNS(ns), sheetNS(alt)],
    [rels, prefix(ns) + "/table", prefix(alt) + "/table"],
    [sheet, prefix(ns), prefix(alt)],
    [
      table,
      "<tableColumn id=",
      '<tableColumn xmlns="' + sheetNS(alt) + '" id=',
    ],
  ])(
    "rejects mixed " + dialect + " markup or links in %s",
    async (key, from, to) => {
      await expect(mutate(key, from, to)).rejects.toMatchObject({
        code: "conflict",
      });
    },
  );
  it.each([
    [table, '<autoFilter ref="B4:D6"/>', '<autoFilter ref="B4:D5"/>'],
    [table, "]]*SalesData", "]]+SalesData"],
    [table, '<tableColumn id="2"', '<tableColumn id="1"'],
    [table, 'name="Unit price"', 'name="Price"'],
    [sheet, "B6*C6", "B6+C6"],
  ])(
    "omits a damaged " +
      dialect +
      " binding without dropping stored data in %s",
    async (key, from, to) => {
      const { workbook, blocked } = await mutate(key, from, to);
      expect(workbook.tables?.map((t) => t.name)).toEqual(["Inventory"]);
      expect(blocked.join()).toContain("binding omitted");
      expect(
        readStoredCell(workbook.sheets[0], { column: 3, row: 5 }),
      ).toMatchObject({ formula: key === sheet ? "B6+C6" : "B6*C6" });
    },
  );
  it("refuses duplicate " + dialect + " IDs across worksheets", async () => {
    await expect(
      mutate(
        "xl/tables/table2.xml",
        'id="2" name="Inventory"',
        'id="1" name="Inventory"',
      ),
    ).rejects.toThrow(/Duplicate table ID/);
  });

  it.each(["<tableColumns>", '<tableColumns count="+003">'])(
    "accepts inferred or explicit " + dialect + " counts %s",
    async (tag) => {
      const { workbook } = await mutate(table, '<tableColumns count="3">', tag);
      expect(workbook.tables).toHaveLength(2);
    },
  );
  it.each([
    '<tableColumns count="0x3">',
    '<tableColumns count="3e0">',
    '<tableColumns count="2"/><tableColumns count="3">',
    '<tableColumns/><tableColumns count="3">',
    '<tableColumns count="2">',
  ])("omits a " + dialect + " table with ambiguous fields %s", async (tag) => {
    const { workbook, blocked } = await mutate(
      table,
      '<tableColumns count="3">',
      tag,
    );
    expect(workbook.tables?.map((t) => t.name)).toEqual(["Inventory"]);
    expect(blocked.join()).toContain("binding omitted");
  });
  it("allows an omitted " + dialect + " tableParts count", async () => {
    expect(
      (await mutate(sheet, '<tableParts count="1">', "<tableParts>")).workbook
        .tables,
    ).toHaveLength(2);
  });
  it.each(["-1", "1.0", "0x1", "1e0"])(
    "refuses an invalid " + dialect + " tableParts count %s",
    async (n) => {
      await expect(
        mutate(
          sheet,
          '<tableParts count="1">',
          '<tableParts count="' + n + '">',
        ),
      ).rejects.toThrow(/table/i);
    },
  );
}

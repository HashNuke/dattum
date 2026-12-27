import { checkWriterDialect } from "./writer-contract.js";
import { it, expect } from "vitest";
import { unzipSync, strFromU8, strToU8, zipSync } from "fflate";
import {
  createWorkbook,
  createSpreadsheet,
  createTableSource,
} from "@dattam/core";
import { decodeXlsx } from "./src/import.js";
import { encodeXlsx } from "./src/export.js";
function fixture() {
  const e = createSpreadsheet({
    workbook: createWorkbook([
      {
        id: "s",
        name: "Sales",
        cells: [
          ["Units", "Unit price", "Amount"],
          [2, 4.5],
        ].flatMap((a, row) =>
          a.map((value, column) => ({ row, column, value })),
        ),
      },
    ]),
  });
  e.defineTable(0, {
    name: "SalesData",
    sheetId: "s",
    row: 0,
    column: 0,
    columns: 3,
    rows: 2,
    product: { field: "Amount", left: "Units", right: "Unit price" },
  });
  e.appendTable(1, "SalesData", [3, 4.5]);
  return e;
}
it("links the grown table and calculated column and recovers a usable source", async () => {
  const e = fixture();
  expect(() => encodeXlsx(e.getWorkbook())).toThrow(/table/i);
  const bytes = encodeXlsx(e.getWorkbook(), "formatted"),
    parts = unzipSync(bytes);
  checkWriterDialect(bytes, "transitional");
  expect(strFromU8(parts["xl/worksheets/_rels/sheet1.xml.rels"])).toContain(
    "../tables/table1.xml",
  );
  const xml = strFromU8(parts["xl/tables/table1.xml"]);
  expect(xml).toContain('ref="A1:C3"');
  expect(xml).toContain(
    "SalesData[[#This Row],[Units]]*SalesData[[#This Row],[Unit price]]",
  );
  const result = await decodeXlsx(bytes);
  const reopened = createSpreadsheet({ workbook: result.workbook }),
    s = createTableSource(reopened, "SalesData");
  expect(s.sum("SalesData[Amount]")).toBe(22.5);
  expect(s.binding().rows).toBe(2);
  s.dispose();
  expect(result.blocked.join()).toMatch(/table/i);
  e.undo();
  expect(
    strFromU8(
      unzipSync(encodeXlsx(e.getWorkbook(), "formatted"))[
        "xl/tables/table1.xml"
      ],
    ),
  ).toContain('ref="A1:C2"');
});
it("never guesses a binding after a broken relationship or an unknown calculated column", async () => {
  const bytes = encodeXlsx(fixture().getWorkbook(), "formatted");
  const files = unzipSync(bytes),
    path = "xl/tables/table1.xml";
  files[path] = strToU8(
    strFromU8(files[path]).replace("]*SalesData", "]+SalesData"),
  );
  const result = await decodeXlsx(zipSync(files));
  expect(result.workbook.tables?.length ?? 0).toBe(0);
  expect(result.blocked.join()).toMatch(/table/i);
  delete files[path];
  await expect(decodeXlsx(zipSync(files))).rejects.toThrow(/table|part/i);
});
const sheet = "xl/worksheets/sheet1.xml",
  table = "xl/tables/table1.xml";
function modified(path: string, pattern: RegExp, replacement: string) {
  const files = unzipSync(encodeXlsx(fixture().getWorkbook(), "formatted"));
  const xml = strFromU8(files[path]);
  expect(xml).toMatch(pattern);
  files[path] = strToU8(xml.replace(pattern, replacement));
  return decodeXlsx(zipSync(files));
}
it("starts at revision zero even with cached calculated columns", async () => {
  const result = await modified(sheet, /<f>A2\*B2<\/f>/, "$&<v>9</v>");
  expect(result.workbook.revision).toBe(0);
});
it("blocks orphaned table metadata", async () => {
  expect(
    (await modified(sheet, /<tableParts.*<\/tableParts>/, "")).blocked.join(),
  ).toMatch(/table/i);
});
it("rejects inconsistent counts", async () => {
  await expect(
    modified(sheet, /<tableParts count="1"/, '<tableParts count="2"'),
  ).rejects.toThrow(/table/i);
});
it.each([
  [/<calculatedColumnFormula>/, '<calculatedColumnFormula array="1">'],
  [/tableColumn id="2"/, 'tableColumn id="1"'],
] as const)("omits unsupported metadata %s", async (pattern, replacement) => {
  const result = await modified(table, pattern, replacement);
  expect(result.workbook.tables?.length ?? 0).toBe(0);
});

it.each(["A2+B2", "A3*B3", "A2*B3", "B2*A2"])(
  "rejects a product binding with a divergent row %s",
  async (formula) => {
    const result = await modified(
      sheet,
      /<f>A2\*B2<\/f>/,
      "<f>" + formula + "</f>",
    );
    expect(result.workbook.tables?.length ?? 0).toBe(0);
    expect(result.blocked.join()).toContain("binding omitted");
  },
);
it("never backfills an overridden product on import", async () => {
  const result = await modified(sheet, /<f>A2\*B2<\/f>/, "<v>9</v>");
  expect(result.workbook.tables?.length ?? 0).toBe(0);
  expect(result.blocked.join()).toContain("binding omitted");
});
it.each([
  ['<autoFilter ref="A2:C3"/>'],
  ['<autoFilter ref="A1:B3"/>'],
  ['<autoFilter ref="A1:C3"/><autoFilter ref="A1:C3"/>'],
  ["<autoFilter/>"],
  ['<autoFilter ref="A1:C3"><filterColumn colId="0"/></autoFilter>'],
])("omits a conflicting or unsupported table filter %s", async (filter) => {
  const result = await modified(table, /<autoFilter ref="A1:C3"\/>/, filter);
  expect(result.workbook.tables?.length ?? 0).toBe(0);
  expect(result.blocked.join()).toContain("binding omitted");
});
it("binds a table without the optional filter", async () => {
  const result = await modified(table, /<autoFilter ref="A1:C3"\/>/, "");
  expect(result.workbook.tables?.[0]?.name).toBe("SalesData");
});

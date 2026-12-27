import { checkWriterDialect } from "./writer-contract.js";
import { it, expect } from "vitest";
import { strFromU8, unzipSync } from "fflate";
import { createWorkbook, readStoredCell } from "@dattam/core";
import { salesTable } from "../../apps/playground/src/sales-table.js";
import { encodeXlsx } from "./src/export.js";
import { decodeXlsx } from "./src/import.js";

const model = salesTable();
const book = model.editor.getWorkbook();
const pivot = {
  source: "SalesData",
  sheetId: "summary",
  revision: book.revision,
  definition: model.getSnapshot().pivot.definition,
};
it("writes a separate editable report with fresh formula results and leaves the original untouched", async () => {
  const bytes = encodeXlsx(book, "formatted", pivot);
  const parts = unzipSync(bytes);
  checkWriterDialect(bytes, "transitional");
  expect(strFromU8(parts["xl/pivotCache/pivotCacheRecords1.xml"])).toContain(
    'count="4"',
  );
  expect(strFromU8(parts["xl/pivotTables/pivotTable1.xml"])).toContain(
    'ref="A1:D5"',
  );
  const imported = await decodeXlsx(bytes);
  expect(imported.pivot?.definition).toMatchObject({
    row: "Region",
    column: "Product",
    value: "Amount",
    aggregate: "sum",
  });
  expect(
    readStoredCell(imported.workbook.sheets[1], { row: 4, column: 3 }),
  ).toBe(40.5);
  expect(book.sheets[1].rows).toBe(0);
});
it.each(["strict", "transitional"] as const)(
  "refuses stale, filtered, data-only or occupied %s exports",
  (dialect) => {
    expect(() =>
      encodeXlsx(book, "formatted", { ...pivot, revision: -1 }, dialect),
    ).toThrow(/stale/i);
    expect(() =>
      encodeXlsx(
        book,
        "formatted",
        {
          ...pivot,
          definition: {
            ...pivot.definition,
            filter: { field: "Product", equals: "Tea" },
          },
        },
        dialect,
      ),
    ).toThrow(/unsupported/i);
    expect(() => encodeXlsx(book, "data-only", pivot, dialect)).toThrow(
      /formatted/i,
    );
    const occupied = createWorkbook([
      {
        id: "summary",
        name: "Summary",
        cells: [{ row: 3, column: 0, value: "Keep" }],
      },
    ]).sheets[0];
    expect(() =>
      encodeXlsx(
        { ...book, sheets: [book.sheets[0], occupied] },
        "formatted",
        pivot,
        dialect,
      ),
    ).toThrow(/empty/i);
  },
);

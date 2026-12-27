import { readFileSync } from "node:fs";
import { strFromU8, unzipSync } from "fflate";
import { expect, it } from "vitest";
import { createWorkbookEditor, readStoredCell } from "@dattum/core";
import { decodeXlsx } from "./src/import.js";
import { preservedXlsx } from "./src/preserve-output.js";

const input = (dialect: string) =>
  new Uint8Array(
    readFileSync(
      new URL("./fixtures/labels-" + dialect + ".xlsx", import.meta.url),
    ),
  );
const table = "xl/sharedStrings.xml";

// Keep an independent account of the labels and saved results. The source
// uses one Coffee item for two orders and one catalog entry.
for (const dialect of ["strict", "transitional"] as const) {
  it(
    "binds the " +
      dialect +
      " shared-label control and keeps its table during a numeric edit",
    async () => {
      const bytes = input(dialect);
      const original = unzipSync(bytes);
      const decoded = await decodeXlsx(bytes);
      expect(decoded.dialect).toBe(dialect);
      expect(decoded.blocked).toEqual([]);
      const { workbook } = decoded;
      expect(workbook.sheets.map((s) => s.name)).toEqual(["Orders", "Catalog"]);
      const [orders, catalog] = workbook.sheets;
      const values = workbook.sheets.flatMap((s) =>
        [0, 1, 2].map((row) => readStoredCell(s, { row, column: 0 })),
      );
      expect(values).toEqual([
        "Coffee",
        "Coffee",
        "Tea",
        "Cocoa",
        "Water",
        "Coffee",
      ]);
      expect(readStoredCell(orders, { row: 2, column: 2 })).toEqual({
        formula: "B3*2",
        cached: 12,
      });
      expect(readStoredCell(catalog, { row: 0, column: 3 })).toEqual({
        formula: "C1+2",
        cached: 8,
      });
      const editor = createWorkbookEditor(workbook);
      editor.apply(0, [{ sheetId: orders.id, row: 0, column: 1, value: 8 }]);
      const result = await preservedXlsx(bytes, editor.getWorkbook());
      expect(result).toMatchObject({
        status: "ready",
        changedCells: 1,
        editedSheets: 1,
        changedParts: 3,
        retainedParts: 5,
        removedCaches: 5,
      });
      if (result.status !== "ready") throw Error(result.status);
      const copy = unzipSync(new Uint8Array(result.bytes));
      expect(copy[table]).toEqual(original[table]);
      expect(strFromU8(copy[table])).toContain('count="6" uniqueCount="4"');
    },
  );
}

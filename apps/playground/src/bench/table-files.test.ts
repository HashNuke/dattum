import { createWorkbookEditor } from "@dattam/core";
import { it, expect } from "vitest";
import { encodeXlsx } from "../../../../packages/xlsx/src/export.js";
import { decodeXlsx } from "../../../../packages/xlsx/src/import.js";
import { makeInventory } from "../../../../packages/xlsx/src/inventory.js";
import { readReport } from "../../../../packages/xlsx/src/report.js";
import { tableFileWorkload, type TableFileCodec } from "./table-files";

const codec: TableFileCodec = {
  async exportXlsx(book, options) {
    expect(options).toMatchObject({
      source: "new",
      mode: "formatted",
      blocked: [],
    });
    return encodeXlsx(book, options.mode, undefined, options.dialect).buffer;
  },
  importXlsx: (bytes) => decodeXlsx(new Uint8Array(bytes)),
  inspectXlsx: async (bytes) =>
    readReport(await makeInventory(new Uint8Array(bytes))),
};
it.each(["strict", "transitional"] as const)(
  "checks the edited last record and linked %s native object before reporting",
  async (dialect) => {
    const report = await tableFileWorkload(200, dialect, codec);
    expect(report).toMatchObject({
      scenario: "xlsx.table",
      version: 1,
      dialect,
      rows: 200,
      total: 1206,
      parts: 8,
      formulas: 200,
      lastAmount: 12,
    });
    expect(report.fileBytes).toBeGreaterThan(0);
    for (const time of [
      report.setupMs,
      report.writeMs,
      report.inspectMs,
      report.openMs,
      report.checkMs,
    ])
      expect(time).toBeGreaterThanOrEqual(0);
  },
);
it("never reports success for a partial inspection or missing table binding", async () => {
  await expect(
    tableFileWorkload(200, "strict", {
      ...codec,
      inspectXlsx: async () => ({
        status: "partial",
        parts: [],
        dialect: null,
      }),
    }),
  ).rejects.toThrow(/graph/);
  await expect(
    tableFileWorkload(200, "strict", {
      ...codec,
      importXlsx: async (bytes) => {
        const opened = await codec.importXlsx(bytes);
        return { ...opened, workbook: { ...opened.workbook, tables: [] } };
      },
    }),
  ).rejects.toThrow(/binding/);
});
it("rejects a wrong target or last-row result before reporting timings", async () => {
  await expect(
    tableFileWorkload(200, "strict", {
      ...codec,
      exportXlsx: async (book) => encodeXlsx(book, "formatted").buffer,
    }),
  ).rejects.toThrow(/dialect/);
  await expect(
    tableFileWorkload(200, "strict", {
      ...codec,
      importXlsx: async (bytes) => {
        const opened = await codec.importXlsx(bytes);
        const editor = createWorkbookEditor(opened.workbook);
        editor.apply(editor.getChangeRevision(), [
          { sheetId: "1", row: 200, column: 0, value: 3 },
        ]);
        return { ...opened, workbook: editor.getWorkbook() };
      },
    }),
  ).rejects.toThrow(/row 201/);
});

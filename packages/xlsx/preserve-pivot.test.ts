import { readFileSync } from "node:fs";
import { expect, it, vi } from "vitest";
import { createWorkbookEditor } from "@dattum/core";
import { decodeXlsx } from "./src/import.js";
import * as reports from "./src/pivot-read.js";
import { preservedXlsx } from "./src/preserve-output.js";

it("reconstructs the report for import only and still refuses to rewrite a pivot source", async () => {
  const bytes = new Uint8Array(
    readFileSync(new URL("./fixtures/pivot-strict.xlsx", import.meta.url)),
  );
  const read = vi.spyOn(reports, "readPivot");
  try {
    const { workbook, pivot } = await decodeXlsx(bytes);
    expect(pivot?.sourceSheetId).toBe("7");
    expect(read).toHaveBeenCalledOnce();
    read.mockClear();
    expect(await preservedXlsx(bytes, workbook)).toEqual({
      status: "unchanged",
    });
    const editor = createWorkbookEditor(workbook);
    editor.apply(workbook.revision, [
      { sheetId: "7", row: 1, column: 1, value: "Desk" },
    ]);
    expect(await preservedXlsx(bytes, editor.getWorkbook())).toEqual({
      status: "refused",
      reason: "package",
    });
    expect(read).not.toHaveBeenCalled();
  } finally {
    read.mockRestore();
  }
});

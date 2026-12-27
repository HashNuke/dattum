import { readFileSync } from "node:fs";
import { expect, it, vi } from "vitest";
import { createWorkbookEditor } from "@dattum/core";
import { decodeXlsx } from "./src/import.js";
import { preservedXlsx } from "./src/preserve-output.js";
import * as usage from "./src/shared-usage.js";
it("collects global owners only for edits that touch the shared table", async () => {
  const bytes = new Uint8Array(
    readFileSync(new URL("./fixtures/dialect-strict.xlsx", import.meta.url)),
  );
  const { workbook } = await decodeXlsx(bytes);
  const editor = createWorkbookEditor(workbook);
  const spy = vi.spyOn(usage, "sharedUsage");
  try {
    const at = { sheetId: workbook.sheets[0].id, row: 0, column: 1 };
    const edit = async (
      row: number,
      column: number,
      value: number | string,
    ) => {
      editor.apply(editor.getChangeRevision(), [{ ...at, row, column, value }]);
      const result = await preservedXlsx(bytes, editor.getWorkbook());
      expect(result.status).toBe("ready");
    };
    await edit(0, 1, 8);
    expect(spy).not.toHaveBeenCalled();
    await edit(1, 0, "Tea");
    expect(spy).not.toHaveBeenCalled();
    await edit(0, 0, "Mocha");
    expect(spy).toHaveBeenCalledTimes(2);
  } finally {
    spy.mockRestore();
  }
});

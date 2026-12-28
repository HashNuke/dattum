import assert from "node:assert/strict";
import { readFile, writeFile } from "node:fs/promises";
import { join } from "node:path";
import type { Page } from "playwright";
import type { Consumer } from "./packed-preservation.js";
import { checkRangeCopy, staleRange } from "./range-copy-control.js";

/** A number edit on Orders cannot skip the saved range on Catalog. */
export async function checkPreservedRanges(page: Page) {
  for (const dialect of ["strict", "transitional"] as const) {
    const name = "exact-ranges-" + dialect + ".xlsx";
    const source = await readFile(
      new URL("../../packages/xlsx/fixtures/" + name, import.meta.url),
    );
    for (const stale of [false, true]) {
      const buffer = stale ? staleRange(source) : source;
      await page
        .locator("input")
        .setInputFiles({ name, buffer, mimeType: "application/octet-stream" });
      const { output, ...report } = await page.evaluate(async () => {
        const {
          importXlsx,
          preparePreservedXlsx,
          createWorkbookEditor,
          readStoredCell,
        } = (window as unknown as { workbooks: Consumer }).workbooks;
        const bytes = await document
          .querySelector("input")!
          .files![0].arrayBuffer();
        const original = new Uint8Array(bytes.slice(0));
        const file = await importXlsx(bytes);
        const editor = createWorkbookEditor(file.workbook);
        const b1 = { row: 0, column: 1 };
        editor.apply(0, [{ ...b1, sheetId: "74", value: 8 }]);
        const copy = await preparePreservedXlsx(bytes, editor.getWorkbook());
        const source = new Uint8Array(bytes);
        if (
          source.length !== original.length ||
          !source.every((n, i) => n === original[i])
        )
          throw Error("Original changed");
        if (copy.status !== "ready")
          return {
            status: copy.status,
            reason: copy.status === "refused" ? copy.reason : undefined,
            evidence: "retainedSheetDimensions" in copy,
            download: "bytes" in copy,
          };
        const reopened = await importXlsx(copy.bytes);
        return {
          status: copy.status,
          kept: copy.retainedSheetDimensions,
          caches: copy.removedCaches,
          dialect: reopened.dialect,
          active: reopened.activeSheetId,
          b1: readStoredCell(reopened.workbook.sheets[0], b1),
          f9: readStoredCell(reopened.workbook.sheets[1], {
            row: 8,
            column: 5,
          }),
          output: Array.from(new Uint8Array(copy.bytes)),
        };
      });
      if (stale) {
        assert.deepEqual(report, {
          status: "refused",
          reason: "worksheet",
          evidence: false,
          download: false,
        });
        continue;
      }
      assert.deepEqual(report, {
        status: "ready",
        kept: 2,
        caches: 3,
        dialect,
        active: "19",
        b1: 8,
        f9: "Water",
      });
      assert(output);
      const data = Buffer.from(output);
      checkRangeCopy(source, data, "number");
      if (process.env.DATTUM_OUTPUT)
        await writeFile(
          join(process.env.DATTUM_OUTPUT, "kept-number-" + dialect + ".xlsx"),
          data,
        );
    }
  }
}

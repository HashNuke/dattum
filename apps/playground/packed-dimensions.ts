import assert from "node:assert/strict";
import { join } from "node:path";
import { readFile, writeFile } from "node:fs/promises";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import type { Page } from "playwright";
import { checkWriterDialect } from "../../packages/xlsx/writer-contract.js";
import type { Consumer } from "./packed-preservation.js";

/** Keep every part identical between the two controls except the stale
 * Catalog dimension. A styled blank can independently block preservation. */
function control(bytes: Buffer, stale: boolean) {
  const parts = unzipSync(bytes);
  for (const n of [1, 2]) {
    const path = "xl/worksheets/sheet" + n + ".xml";
    const xml = strFromU8(parts[path]);
    const cell = xml.replace(
      '<c r="B3" s="1"/>',
      '<c r="B3" s="1"><v>5</v></c>',
    );
    parts[path] = strToU8(
      n === 2 && stale ? cell : cell.replace(/<dimension [^>]+\/>/, ""),
    );
  }
  return Buffer.from(zipSync(parts, { mtime: new Date(2000, 0, 1) }));
}

/** A declaration smaller than the real cells remains advisory in the
 * installed worker. It cannot grant an edited-copy capability. */
export async function checkDimensions(page: Page) {
  for (const dialect of ["strict", "transitional"] as const) {
    const name = "dimensions-" + dialect + ".xlsx";
    const bytes = await readFile(
      new URL("../../packages/xlsx/fixtures/" + name, import.meta.url),
    );
    for (const kind of ["sample", "absent", "stale"]) {
      const sample = kind === "sample";
      const absent = kind === "absent";
      await page.locator("input").setInputFiles({
        name,
        buffer: sample ? bytes : control(bytes, !absent),
        mimeType: "application/octet-stream",
      });
      const { fresh, ...result } = await page.evaluate(async (rebuild) => {
        const {
          importXlsx,
          exportXlsx,
          reviewXlsxExport,
          createWorkbookEditor,
          readStoredCell,
          preparePreservedXlsx,
        } = (window as unknown as { workbooks: Consumer }).workbooks;
        const source = await document
          .querySelector("input")!
          .files![0].arrayBuffer();
        const before = new Uint8Array(source.slice(0));
        const file = await importXlsx(source);
        const reports = file.sheetDimensions!;
        const editor = createWorkbookEditor(file.workbook);
        const address = { row: 8, column: 5 };
        editor.apply(0, [{ sheetId: "19", ...address, value: "Juice" }]);
        const current = editor.getWorkbook();
        const copy = await preparePreservedXlsx(source, current);
        let fresh;
        if (rebuild) {
          const options = {
            mode: "data-only",
            dialect: file.dialect,
            blocked: file.blocked,
            activeSheetId: file.activeSheetId,
            includeSheetDimensions: true,
          } as const;
          await reviewXlsxExport(current, options);
          const data = await exportXlsx(current, options);
          const reopened = await importXlsx(data);
          fresh = {
            bytes: Array.from(new Uint8Array(data)),
            active: reopened.activeSheetId,
            reports: reopened.sheetDimensions,
            edited: readStoredCell(reopened.workbook.sheets[1], address),
          };
        }
        return {
          fresh,
          dialect: file.dialect,
          reports,
          active: file.activeSheetId,
          frozen:
            Object.isFrozen(reports) &&
            reports.every(
              (r) =>
                Object.isFrozen(r) &&
                Object.isFrozen(r.declaration) &&
                Object.isFrozen(r.outside),
            ),
          original: readStoredCell(file.workbook.sheets[1], address),
          edited: readStoredCell(current.sheets[1], address),
          changed:
            source.byteLength !== before.byteLength ||
            new Uint8Array(source).some((b, i) => b !== before[i]),
          status: copy.status,
          produced: "bytes" in copy,
        };
      }, sample);
      if (sample) {
        assert(fresh);
        const data = Uint8Array.from(fresh.bytes);
        checkWriterDialect(data, dialect);
        const parts = unzipSync(data);
        const sheet = (n: number) =>
          strFromU8(parts["xl/worksheets/sheet" + n + ".xml"]);
        assert(sheet(1).includes('<dimension ref="A1:E3"/><sheetData>'));
        assert(sheet(2).includes('<dimension ref="A1:F9"/><sheetViews>'));
        assert.equal(fresh.active, "2");
        assert.equal(fresh.edited, "Juice");
        assert.deepEqual(
          fresh.reports,
          ["A1:E3", "A1:F9"].map((ref, i) => ({
            sheetId: String(i + 1),
            declaration: { status: "valid", ref },
            cellRecords: ref,
          })),
        );
        if (process.env.DATTUM_OUTPUT)
          await writeFile(
            join(
              process.env.DATTUM_OUTPUT,
              "range-worker-" + dialect + ".xlsx",
            ),
            data,
          );
      }
      assert.deepEqual(result, {
        dialect,
        reports: [
          {
            sheetId: "74",
            declaration: sample
              ? { status: "valid", ref: "A1:E3" }
              : { status: "absent" },
            cellRecords: "A1:E3",
          },
          {
            sheetId: "19",
            cellRecords: "A1:F9",
            ...(absent
              ? { declaration: { status: "absent" } }
              : {
                  declaration: { status: "valid", ref: "A1" },
                  outside: { address: sample ? "F9" : "B3", kind: "content" },
                }),
          },
        ],
        active: "19",
        frozen: true,
        original: "Water",
        edited: "Juice",
        changed: false,
        status: absent ? "ready" : "refused",
        produced: absent,
      });
    }
  }
}

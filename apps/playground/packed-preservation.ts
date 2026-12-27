import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { build } from "esbuild";
import type { Browser, Page } from "playwright";

type Consumer = Pick<
  typeof import("@dattum/core"),
  "createWorkbookEditor" | "readStoredCell"
> &
  Pick<
    typeof import("@dattum/xlsx"),
    "exportXlsx" | "importXlsx" | "inputLimit" | "XlsxError"
  > &
  Pick<typeof import("@dattum/xlsx/preserve"), "preparePreservedXlsx">;

/** Resolve the opening ID inside each file. A fresh export assigns new IDs,
 * whereas the edited copy is tied to the exact original roster. */
async function checkOpening(page: Page) {
  for (const dialect of ["strict", "transitional"] as const) {
    const name = "opening-" + dialect + ".xlsx";
    await page.locator("input").setInputFiles({
      name,
      mimeType: "application/octet-stream",
      buffer: readFileSync(
        new URL("../../packages/xlsx/fixtures/" + name, import.meta.url),
      ),
    });
    const result = await page.evaluate(async () => {
      const {
        importXlsx,
        exportXlsx,
        preparePreservedXlsx,
        createWorkbookEditor,
      } = (window as unknown as { workbooks: Consumer }).workbooks;
      const source = await document
        .querySelector("input")!
        .files![0].arrayBuffer();
      const file = await importXlsx(source);
      const editor = createWorkbookEditor(file.workbook);
      const first = file.workbook.sheets[0].id;
      editor.apply(0, [{ sheetId: first, row: 0, column: 1, value: 8 }]);
      const book = editor.getWorkbook();
      const copy = await preparePreservedXlsx(source, book);
      if (copy.status !== "ready") throw Error(copy.status);
      const fresh = await exportXlsx(book, {
        mode: "data-only",
        dialect: file.dialect,
        blocked: file.blocked,
        activeSheetId: first,
      });
      const opened = [
        file,
        await importXlsx(copy.bytes),
        await importXlsx(fresh),
      ];
      return opened.map((view) => [
        view.dialect,
        view.workbook.sheets.find((s) => s.id === view.activeSheetId)?.name,
      ]);
    });
    assert.deepEqual(result, [
      [dialect, "Catalog"],
      [dialect, "Catalog"],
      [dialect, "Orders"],
    ]);
  }
}

/** Exercise the installed entry, including cancellation after dispatch and
 * the shared error class. Only an explicit edit can produce new bytes. */
export async function checkPreservation(
  browser: Browser,
  dir: string,
  preservationGzip: number,
) {
  const bundle = await build({
    stdin: {
      resolveDir: dir,
      contents: `
    export { exportXlsx, importXlsx, inputLimit, XlsxError } from "@dattum/xlsx";
    export { preparePreservedXlsx } from "@dattum/xlsx/preserve";
    export { createWorkbookEditor,readStoredCell } from "@dattum/core";`,
    },
    bundle: true,
    globalName: "workbooks",
    format: "iife",
    write: false,
    minify: true,
    target: "es2022",
  });
  const page = await browser.newPage();
  const errors: Error[] = [];
  page.on("pageerror", (error) => errors.push(error));
  try {
    await page.context().setOffline(true);
    await page.setContent('<input type="file">');
    await page.addScriptTag({ content: bundle.outputFiles[0].text });
    const fixture = readFileSync(
      new URL(
        "../../packages/xlsx/fixtures/metadata-strict.xlsx",
        import.meta.url,
      ),
    );
    await page.locator("input").setInputFiles({
      name: "orders.xlsx",
      buffer: fixture,
      mimeType: "application/octet-stream",
    });
    const report = await page.evaluate(async () => {
      const {
        importXlsx,
        inputLimit,
        XlsxError,
        createWorkbookEditor,
        readStoredCell,
        preparePreservedXlsx: prepare,
      } = (window as unknown as { workbooks: Consumer }).workbooks;
      const bytes = await document
        .querySelector("input")!
        .files![0].arrayBuffer();
      const before = new Uint8Array(bytes).slice();
      const Native = window.Worker;
      let starts = 0,
        stops = 0;
      window.Worker = class extends Native {
        constructor(...args: ConstructorParameters<typeof Worker>) {
          super(...args);
          starts++;
        }
        terminate() {
          stops++;
          super.terminate();
        }
      };
      try {
        const { workbook } = await importXlsx(bytes);
        const editor = createWorkbookEditor(workbook);
        const cell = { row: 0, column: 1 };
        const target = { sheetId: workbook.sheets[0].id, ...cell };
        const label = { row: 1, column: 0 };
        const textCell = { ...label, sheetId: target.sheetId };
        editor.apply(0, [
          { ...target, value: 8 },
          { ...textCell, row: 0, value: "Tea" },
          { ...textCell, value: "Café & <Tea> 🫖" },
        ]);
        const snapshot = editor.getWorkbook();
        const tooLarge = prepare(new ArrayBuffer(inputLimit + 1), snapshot);
        const startsAfterLimit = starts;
        const abort = new AbortController();
        const pending = prepare(bytes, snapshot, { signal: abort.signal });
        abort.abort();
        const [limit, cancellation] = (
          await Promise.allSettled([tooLarge, pending])
        ).map((entry) => {
          if (
            entry.status !== "rejected" ||
            !(entry.reason instanceof XlsxError)
          )
            throw Error("Expected shared XLSX error");
          return entry.reason.code;
        });
        const start = performance.now();
        const result = await prepare(bytes, snapshot);
        const durationMs = performance.now() - start;
        if (result.status !== "ready") throw Error(result.status);
        const copy = await importXlsx(result.bytes);
        const startsAfterReopen = starts;
        const unchanged = await prepare(bytes, workbook);
        editor.apply(editor.getChangeRevision(), [
          { ...textCell, value: " Tea" },
        ]);
        const refused = await prepare(bytes, editor.getWorkbook());
        return {
          dialect: copy.dialect,
          original: readStoredCell(workbook.sheets[0], cell),
          reopened: readStoredCell(copy.workbook.sheets[0], cell),
          sharedLabel: readStoredCell(copy.workbook.sheets[0], {
            row: 0,
            column: 0,
          }),
          sharedStrings: result.sharedStrings,
          label: readStoredCell(copy.workbook.sheets[0], label),
          issue: refused.status === "refused" ? refused.textIssue : undefined,
          formula: readStoredCell(copy.workbook.sheets[0], {
            row: 0,
            column: 2,
          }),
          durationMs,
          removedCaches: result.removedCaches,
          sourceLocation: result.sourceLocation,
          documentIds: result.documentIds,
          intact:
            bytes.byteLength === before.length &&
            new Uint8Array(bytes).every((v, i) => v === before[i]),
          unchanged: unchanged.status,
          reason: refused.status === "refused" ? refused.reason : null,
          leaked: "bytes" in unchanged || "bytes" in refused,
          cancellation,
          limit,
          startsAfterLimit,
          startsAfterReopen,
          starts,
          stops,
        };
      } finally {
        window.Worker = Native;
      }
    });
    await checkOpening(page);
    assert.deepEqual(errors, []);
    assert(Number.isFinite(report.durationMs) && report.durationMs >= 0);
    const { durationMs, ...facts } = report;
    assert.deepEqual(facts, {
      dialect: "strict",
      original: 5,
      reopened: 8,
      sharedLabel: "Tea",
      sharedStrings: {
        references: 1,
        originalEntries: 1,
        entries: 1,
        reindexedCells: 0,
        tableChanged: true,
      },
      label: "Café & <Tea> 🫖",
      issue: { row: 1, column: 0, sheetIndex: 0, kind: "edgeSpace" },
      formula: { formula: "B1*2" },
      removedCaches: 1,
      sourceLocation: true,
      documentIds: true,
      intact: true,
      unchanged: "unchanged",
      reason: "edit",
      leaked: false,
      cancellation: "cancelled",
      limit: "limit",
      startsAfterLimit: 1,
      startsAfterReopen: 4,
      starts: 6,
      stops: 6,
    });
    console.log(
      JSON.stringify({
        scenario: "xlsx.preservation",
        preservationGzip,
        durationMs,
        ...facts,
      }),
    );
  } finally {
    await page.close();
  }
}

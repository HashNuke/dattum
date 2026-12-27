import { checkPreservedRanges } from "./packed-kept-ranges.js";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { checkDimensions } from "./packed-dimensions.js";
import { build } from "esbuild";
import type { Browser, Page } from "playwright";

import {
  checkHiddenDownloads,
  checkReopenedHiddenSheet,
} from "./packed-hidden-output.js";

export type Consumer = Pick<
  typeof import("@dattum/core"),
  | "createWorkbook"
  | "createWorkbookPresenter"
  | "createAuthoredWorkbook"
  | "createWorkbookEditor"
  | "readStoredCell"
> &
  Pick<
    typeof import("@dattum/xlsx"),
    | "reviewXlsxExport"
    | "exportXlsx"
    | "importXlsx"
    | "createRestorableXlsx"
    | "inputLimit"
    | "XlsxError"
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

/** Prove both the import opt-in and the independent writer guards through
 * the installed web workers. A partial client projection cannot authorize
 * saving over hidden sheets retained in the original. */
async function checkHidden(page: Page) {
  for (const dialect of ["strict", "transitional"]) {
    const name = "hidden-links-" + dialect + ".xlsx";
    const buffer = readFileSync(
      new URL("../../packages/xlsx/fixtures/" + name, import.meta.url),
    );
    await page
      .locator("input")
      .setInputFiles({ name, mimeType: "application/octet-stream", buffer });
    const result = await page.evaluate(async () => {
      const { importXlsx, exportXlsx, preparePreservedXlsx, XlsxError } = (
        window as unknown as { workbooks: Consumer }
      ).workbooks;
      const source = await document
        .querySelector("input")!
        .files![0].arrayBuffer();
      const before = new Uint8Array(source.slice(0));
      const check = {
        async refusal(promise: Promise<unknown>) {
          try {
            await promise;
            return "accepted";
          } catch (error) {
            if (error instanceof XlsxError) return error.code;
            throw error;
          }
        },
      };
      const legacy = await check.refusal(importXlsx(source));
      const { workbook, blocked, activeSheetId } = await importXlsx(source, {
        includeHiddenSheets: true,
      });
      const states = workbook.sheets.map((s) => s.visibility ?? "visible");
      const fresh = await check.refusal(
        exportXlsx(workbook, { mode: "data-only", blocked: [] }),
      );
      const review = await preparePreservedXlsx(source, workbook);
      const flattened = {
        ...workbook,
        sheets: workbook.sheets.map((s) => ({ ...s, visibility: undefined })),
      };
      const counts = flattened.sourceHiddenSheets;
      const exposed = await check.refusal(
        exportXlsx(flattened, {
          mode: "formatted",
          source: "new",
          blocked: [],
        }),
      );
      const shown = await preparePreservedXlsx(source, flattened);
      // A caller can reconstruct a snapshot. Still reject based on the
      // original XLSX even if they discard both kinds of visibility metadata.
      delete flattened.sourceHiddenSheets;
      const altered = await check.refusal(
        preparePreservedXlsx(source, flattened),
      );
      const after = new Uint8Array(source);
      return {
        legacy,
        activeSheetId,
        states,
        blocked: blocked.some((s) => s.includes("2 hidden worksheets")),
        fresh,
        review: review.status,
        counts,
        exposed,
        shown: shown.status,
        altered,
        intact:
          before.length === after.length &&
          before.every((x, i) => after[i] === x),
      };
    });
    assert.deepEqual(result, {
      legacy: "unsupported",
      activeSheetId: "13",
      states: ["hidden", "visible", "veryHidden", "visible"],
      blocked: true,
      fresh: "unsupported",
      review: "refused",
      counts: { hidden: 1, veryHidden: 1 },
      exposed: "unsupported",
      shown: "refused",
      altered: "unsupported",
      intact: true,
    });
  }
}

/** Verify the client-side grant after a real worker transfer. In particular,
 * Calc's sole hidden worksheet can become visible without clearing its source
 * counts or making the original eligible for edited downloads. */
async function checkRestoration(page: Page) {
  for (const name of [
    "hidden-links-strict",
    "hidden-links-transitional",
    "hidden-calc",
  ]) {
    await page.locator("input").setInputFiles({
      name: name + ".xlsx",
      mimeType: "application/octet-stream",
      buffer: readFileSync(
        new URL(
          "../../packages/xlsx/fixtures/" + name + ".xlsx",
          import.meta.url,
        ),
      ),
    });
    const report = await page.evaluate(async () => {
      const {
        importXlsx,
        createRestorableXlsx,
        exportXlsx,
        XlsxError,
        createWorkbookPresenter,
        createAuthoredWorkbook,
        preparePreservedXlsx,
      } = (window as unknown as { workbooks: Consumer }).workbooks;
      const bytes = await document
        .querySelector("input")!
        .files![0].arrayBuffer();
      const input = await importXlsx(bytes, { includeHiddenSheets: true });
      const check = {
        refuses(file: typeof input) {
          try {
            createRestorableXlsx(file);
            return false;
          } catch (e) {
            return e instanceof XlsxError && e.code === "invalid";
          }
        },
      };
      const clone = check.refuses(structuredClone(input));
      const { visibility, editor } = createRestorableXlsx(input);
      const view = createWorkbookPresenter(editor);
      try {
        const choices = visibility.listHidden();
        const id = choices[0].id;
        if (input.activeSheetId !== undefined)
          view.activate(input.activeSheetId);
        const first = view.getSnapshot().sheetId;
        visibility.show(0, id);
        const stayed = view.getSnapshot().sheetId === first;
        view.activate(id);
        const current = editor.getWorkbook();
        const copy = await preparePreservedXlsx(bytes, current);
        let fresh = false,
          authored = false;
        try {
          await exportXlsx(current, { mode: "data-only", blocked: [] });
        } catch (e) {
          fresh = e instanceof XlsxError && e.code === "unsupported";
        }
        try {
          createAuthoredWorkbook({
            source: "new",
            visibility: true,
            workbook: structuredClone(current),
          });
        } catch (e) {
          authored = e instanceof Error && /imported/i.test(e.message);
        }
        const visible = current.sheets.filter((s) => !s.visibility).length;
        const activated = view.getSnapshot().sheetId === id;
        const undone = editor.undo() && view.getSnapshot().sheetId !== id;
        const redone = editor.redo() && visibility.listHidden().length === 0;
        return {
          clone,
          reuse: check.refuses(input),
          choices: choices.map((s) => s.label),
          fromFirst: id === input.workbook.sheets[0].id,
          canHide: "hide" in visibility,
          stayed,
          activated,
          visible,
          hidden: current.sourceHiddenSheets?.hidden,
          original: input.workbook.sheets[0].visibility,
          copy: copy.status,
          fresh,
          authored,
          undone,
          redone,
        };
      } finally {
        view.dispose();
      }
    });
    assert.deepEqual(
      report,
      {
        clone: true,
        reuse: true,
        choices: ["Rates"],
        fromFirst: true,
        canHide: false,
        stayed: true,
        activated: true,
        visible: 3,
        hidden: 1,
        original: "hidden",
        copy: "refused",
        fresh: true,
        authored: true,
        undone: true,
        redone: true,
      },
      name,
    );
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
    export { exportXlsx, reviewXlsxExport, importXlsx, createRestorableXlsx, inputLimit, XlsxError } from "@dattum/xlsx";
    export { preparePreservedXlsx } from "@dattum/xlsx/preserve";
    export { createWorkbook,createAuthoredWorkbook,createWorkbookPresenter,createWorkbookEditor,readStoredCell } from "@dattum/core";`,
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
    await checkDimensions(page);
    await checkPreservedRanges(page);
    await checkHidden(page);
    await checkRestoration(page);
    await checkHiddenDownloads(page);
    await checkReopenedHiddenSheet(page);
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

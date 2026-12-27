import assert from "node:assert/strict";
import { writeFile } from "node:fs/promises";
import { join } from "node:path";
import type { Page } from "playwright";
import type { Consumer } from "./packed-preservation.js";
import { hiddenOutputSample } from "../../packages/xlsx/hidden-output-sample.js";
import { checkHiddenOutput } from "../../packages/xlsx/hidden-output-contract.js";

/** Exercise the packaged blob worker offline. Keep the independent XML
 * checks separate from Dattum's own reimport of the exact same bytes. */
export async function checkHiddenDownloads(page: Page) {
  for (const dialect of ["strict", "transitional"] as const) {
    for (const mode of ["data-only", "formatted"] as const) {
      for (const explicit of [false, true]) {
        const report = await page.evaluate(
          async ({ source, mode, dialect, explicit }) => {
            const {
              exportXlsx,
              reviewXlsxExport,
              importXlsx,
              XlsxError,
              createRestorableXlsx,
              readStoredCell,
            } = (window as unknown as { workbooks: Consumer }).workbooks;
            const options = {
              mode,
              dialect,
              source: "new",
              blocked: [],
              includeHiddenSheets: true,
              activeSheetId: explicit ? "13" : undefined,
            } as const;
            const summary = await reviewXlsxExport(source, options);
            const data = await exportXlsx(source, options);
            const reopened = await importXlsx(data, {
              includeHiddenSheets: true,
            });
            const { workbook, activeSheetId } = reopened;
            const { editor, visibility } = createRestorableXlsx(reopened);
            const choices = visibility.listHidden();
            visibility.show(0, choices[0].id);
            const shown = editor.getWorkbook().sheets;
            let refused = false;
            try {
              await exportXlsx(workbook, { ...options, activeSheetId });
            } catch (e) {
              refused = e instanceof XlsxError && e.code === "unsupported";
            }
            return {
              data: Array.from(new Uint8Array(data)),
              summary,
              choices: choices.map(({ label }) => label),
              remaining: visibility.listHidden().length,
              shown: shown.map((s) => s.visibility ?? "visible"),
              quantity: readStoredCell(shown[0], { row: 1, column: 1 }),
              formula: readStoredCell(shown[0], { row: 1, column: 2 }),
              refused,
              states: workbook.sheets.map((s) => s.visibility ?? "visible"),
              counts: workbook.sourceHiddenSheets,
              opening: workbook.sheets.find((s) => s.id === activeSheetId)
                ?.name,
            };
          },
          { source: hiddenOutputSample(), mode, dialect, explicit },
        );
        const bytes = Uint8Array.from(report.data);
        checkHiddenOutput(bytes, dialect, explicit ? 3 : 1, mode);
        const opening = explicit ? "Catalog" : "Orders";
        assert.deepEqual(report.summary, {
          mode,
          dialect,
          hidden: 1,
          veryHidden: 1,
          openingSheet: opening,
        });
        assert.equal(report.refused, true);
        assert.deepEqual(report.choices, ["Rates"]);
        assert.equal(report.remaining, 0);
        assert.deepEqual(report.shown, [
          "visible",
          "visible",
          "veryHidden",
          "visible",
        ]);
        assert.equal(report.quantity, 3);
        assert.deepEqual(report.formula, { formula: "B2*2" });
        assert.deepEqual(report.states, [
          "hidden",
          "visible",
          "veryHidden",
          "visible",
        ]);
        assert.deepEqual(report.counts, { hidden: 1, veryHidden: 1 });
        assert.equal(report.opening, opening);
        const name =
          "hidden-worker-" +
          mode +
          "-" +
          dialect +
          "-" +
          (explicit ? "explicit" : "default") +
          ".xlsx";
        if (process.env.DATTUM_OUTPUT)
          await writeFile(join(process.env.DATTUM_OUTPUT, name), bytes);
      }
    }
  }
}

/** After reimport the source marker survives showing the only hidden
 * sheet, editing it, cloning the result and omitting every blocked reason. */
export async function checkReopenedHiddenSheet(page: Page) {
  const result = await page.evaluate(async () => {
    const {
      createWorkbook,
      readStoredCell,
      createRestorableXlsx,
      reviewXlsxExport,
      importXlsx,
      exportXlsx,
      XlsxError,
    } = (window as unknown as { workbooks: Consumer }).workbooks;
    const book = createWorkbook([
      { id: "a", name: "Main" },
      {
        id: "b",
        name: "NotesCanary",
        visibility: "hidden",
        cells: [{ row: 0, column: 0, value: 123 }],
      },
    ]);
    const settings = {
      mode: "formatted",
      source: "new",
      includeHiddenSheets: true,
      blocked: [],
    } as const;
    const bytes = await exportXlsx(book, settings);
    const reopened = await importXlsx(bytes, { includeHiddenSheets: true });
    const { editor, visibility } = createRestorableXlsx(reopened);
    const [{ id }] = visibility.listHidden();
    visibility.show(0, id);
    editor.apply(1, [{ sheetId: id, row: 0, column: 0, value: 125 }]);
    const live = editor.getWorkbook();
    let refused = 0;
    for (const snapshot of [live, structuredClone(live)]) {
      for (const flag of [true, false, undefined]) {
        for (const mode of ["formatted", "data-only"] as const) {
          for (const run of [reviewXlsxExport, exportXlsx]) {
            const choice =
              flag === undefined ? {} : { includeHiddenSheets: flag };
            try {
              await run(snapshot, {
                mode,
                blocked: [],
                source: "new",
                ...choice,
              });
            } catch (e) {
              if (
                !(e instanceof XlsxError) ||
                e.code !== "unsupported" ||
                e.message.includes("NotesCanary")
              )
                throw e;
              refused++;
            }
          }
        }
      }
    }
    return {
      refused,
      before: readStoredCell(reopened.workbook.sheets[1], {
        row: 0,
        column: 0,
      }),
      edited: readStoredCell(live.sheets[1], { row: 0, column: 0 }),
      revision: live.revision,
      counts: live.sourceHiddenSheets,
      states: live.sheets.map((s) => s.visibility ?? "visible"),
    };
  });
  assert.deepEqual(result, {
    refused: 24,
    before: 123,
    edited: 125,
    revision: 2,
    counts: { hidden: 1, veryHidden: 0 },
    states: ["visible", "visible"],
  });
}

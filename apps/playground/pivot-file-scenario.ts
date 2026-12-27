import { readFile } from "node:fs/promises";
import assert from "node:assert/strict";
import type { Page } from "playwright";
import { readStoredCell } from "@dattum/core";
import { decodeXlsx } from "../../packages/xlsx/src/import.js";
import { checkWriterDialect } from "../../packages/xlsx/writer-contract.js";

/** Download the unmodified example before any source or field changes. */
export async function exercisePivotFiles(p: Page) {
  const format = p.getByRole("group", { name: "Download format" });
  const strict = format.getByRole("radio", { name: "Strict", exact: true });
  const transitional = format.getByRole("radio", {
    name: "Transitional",
    exact: true,
  });
  assert(await transitional.isChecked());
  await strict.press("Space");
  for (const [label, report] of [
    ["Download PivotTable", true],
    ["Download Sales table", false],
  ] as const) {
    const action = p.getByRole("button", { name: label, exact: true });
    const cancel = p.getByRole("button", {
      name: "Cancel download",
      exact: true,
    });
    // Hold one worker so the abort and keyboard focus checks are deterministic.
    const previous = await p.evaluateHandle(() => {
      const original = Worker.prototype.postMessage;
      Worker.prototype.postMessage = function () {
        Worker.prototype.postMessage = original;
      };
      return original;
    });
    await action.press("Enter");
    await cancel.waitFor();
    // Wait for dynamic import and the first post, so the hold cannot affect
    // the retry when the codec starts cold.
    await p.waitForFunction(
      (fn) => Worker.prototype.postMessage === fn,
      previous,
    );
    await previous.dispose();
    assert(
      await cancel.evaluate((el) => el === document.activeElement),
      "Cancel should retain keyboard focus",
    );
    assert(await strict.isDisabled());
    await p.keyboard.press("Enter");
    await action.waitFor();
    assert(await action.evaluate((el) => el === document.activeElement));
    const [download] = await Promise.all([
      p.waitForEvent("download"),
      p.keyboard.press("Enter"),
    ]);
    await action.waitFor();
    assert(await action.evaluate((el) => el === document.activeElement));
    await p
      .getByText("Checked all 4 sales in worksheet order.", { exact: true })
      .waitFor({ timeout: 3000 });
    const name = report ? "sales-pivot-strict.xlsx" : "sales-table-strict.xlsx";
    assert.equal(download.suggestedFilename(), name);
    const bytes = new Uint8Array(await readFile(await download.path()));
    checkWriterDialect(bytes, "strict");
    const result = await decodeXlsx(bytes);
    assert.equal(result.dialect, "strict");
    assert.equal(result.workbook.tables?.[0]?.name, "SalesData");
    assert.equal(result.workbook.tables?.[0]?.product?.field, "Amount");
    if (report) {
      assert.equal(result.pivot?.range, "A1:E5");
      assert.equal(result.pivot?.definition.value, "Amount");
      assert.equal(
        readStoredCell(result.workbook.sheets[1], { row: 4, column: 3 }),
        40.5,
      );
    } else assert.equal(result.pivot, undefined);
    if (process.env.DATTUM_OUTPUT)
      await download.saveAs(process.env.DATTUM_OUTPUT + "/" + name);
    assert(await strict.isChecked());
  }
  await transitional.check();
}

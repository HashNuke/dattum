import { startExample } from "./example-mode.js";
import { exercisePivotMeasurements } from "./pivot-measurements.js";
import { exercisePivotFiles } from "./pivot-file-scenario.js";
import { exerciseTableFileMeasurements } from "./table-file-scenario.js";
import { readFile } from "node:fs/promises";
import { decodeXlsx } from "../../packages/xlsx/src/import.js";
import { numberFormatAt } from "@dattum/core";
import assert from "node:assert/strict";
import { chromium } from "playwright";
import { preview } from "vite";
const { measure } = startExample("pivots");
const server = await preview({
  root: "apps/playground",
  preview: { host: "127.0.0.1", port: 43132 },
});
try {
  const browser = await chromium.launch({
    executablePath: process.env.DATTUM_CHROMIUM,
  });
  try {
    const p = await browser.newPage();
    p.setDefaultTimeout(5000);
    const errors: Error[] = [];
    p.on("pageerror", (error) => errors.push(error));
    await p.goto(server.resolvedUrls!.local[0] + "demos/workbooks/");
    const b = (name: string) => p.getByRole("button", { name, exact: true });
    const see = (text: string) =>
      p.getByText(text, { exact: true }).first().waitFor();
    await see("Ready for offline use");
    await p.context().setOffline(true);
    await p.getByRole("link", { name: "All playgrounds" }).click();
    await p
      .getByRole("link", {
        name: "Summarize sales with a pivot table",
        exact: true,
      })
      .click();
    await see("SalesData · A1:E5");
    await see("Table $40.50");
    await exercisePivotFiles(p);
    await p.getByText("Developer details", { exact: true }).click();
    await b("Try duplicate headers").click();
    await see("Duplicate table header");
    await b("Sort units").click();
    assert.equal(
      await b("Filter Product").locator("svg.lucide[aria-hidden=true]").count(),
      1,
    );
    await b("Filter Product").click();
    await p.getByLabel("Filter value").fill("Tea");
    await b("Apply filter").click();
    await see("2 of 4 rows");
    await p.getByLabel("Filter field").selectOption("Units");
    await p
      .getByRole("combobox", { name: "Condition", exact: true })
      .selectOption("gt");
    await p.getByLabel("Filter value").fill("oops");
    await b("Apply filter").click();
    await see("Enter a number");
    await p.getByLabel("Filter value").fill("2");
    await b("Apply filter").click();
    await see("1 of 4 rows");
    await see("Grand total $40.50");
    await b("Remove Units").click();
    await p.keyboard.press("Escape");
    await see("2 of 4 rows");
    await p.getByLabel("Units in C2").fill("4");
    await b("Save C2").click();
    await see("Table $49.50");
    await see("Source changed. Refresh to update the report.");
    await b("Refresh pivot").click();
    await see("Grand total $49.50");
    await p.getByLabel("Report filter").selectOption("Tea");
    await see("Grand total $31.50");
    assert(await b("Download PivotTable").isDisabled());
    await see(
      "Choose Sum of Amount by Region and Product with no report filter.",
    );
    await b("Grand total $31.50").click();
    await see("Source rows 2, 4");
    await p.getByLabel("Report filter").selectOption("");
    await b("Append West Tea").click();
    await see("Fixed $49.50");
    await see("Table $54.00");
    await see("C6*D6");
    await b("Refresh pivot").click();
    await see("Grand total $54.00");
    const report = p.waitForEvent("download");
    await b("Download PivotTable").click();
    const out = await report;
    const parsed = await decodeXlsx(
      new Uint8Array(await readFile(await out.path())),
    );
    assert.equal(parsed.dialect, "transitional");
    assert.equal(parsed.pivot?.range, "A1:E6");
    if (process.env.DATTUM_OUTPUT)
      await out.saveAs(process.env.DATTUM_OUTPUT + "/pivot.xlsx");
    await p.getByLabel("Summarize by").selectOption("count");
    await see("Grand total 5");
    await p
      .locator('[draggable=true][data-field="Product"]')
      .dragTo(p.locator('[data-axis="row"]'));
    assert.equal(
      await p.getByRole("combobox", { name: "Rows", exact: true }).inputValue(),
      "Product",
    );
    await p
      .getByRole("combobox", { name: "Rows", exact: true })
      .selectOption("Region");
    await b("Clear filters").click();
    await see("5 of 5 rows");
    const download = p.waitForEvent("download");
    await b("Download Sales table").click();
    const file = await download;
    const { workbook } = await decodeXlsx(
      new Uint8Array(await readFile(await file.path())),
    );
    for (const column of [3, 4])
      assert.equal(
        numberFormatAt(workbook, {
          sheetId: workbook.sheets[0].id,
          row: 5,
          column,
        }),
        '"$"#,##0.00',
      );
    if (process.env.DATTUM_OUTPUT)
      await file.saveAs(process.env.DATTUM_OUTPUT + "/sales-table.xlsx");
    await see("Reopened SalesData · 5 records · $54.00");
    await b("Undo source").click();
    await see("Table $49.50");
    await b("Redo source").click();
    await see("Table $54.00");
    await b("Reset Sales").click();
    await see("Table $40.50");
    await b("Open Calc example").click();
    await see("Editable copy of the Calc example · Sales A1:E5");
    await p
      .getByRole("combobox", { name: "Rows", exact: true })
      .selectOption("Product");
    const strict = p
      .getByRole("group", { name: "Download format" })
      .getByRole("radio", { name: "Strict", exact: true });
    await strict.check();
    await p.getByLabel("Units in C2").fill("4");
    await b("Save C2").click();
    assert(await strict.isChecked());
    assert(await b("Download PivotTable").isDisabled());
    await b("Refresh pivot").click();
    await see("Grand total $49.50");
    const moved = p.waitForEvent("download");
    await b("Download PivotTable").click();
    const movedResult = await decodeXlsx(
      new Uint8Array(await readFile(await (await moved).path())),
    );
    assert.equal(movedResult.pivot?.definition.row, "Product");
    assert.equal(movedResult.dialect, "strict");
    if (measure) {
      // Worker source loads separately. Exercise offline editing first.
      await p.context().setOffline(false);
      await p.getByText("Developer details", { exact: true }).click();
      await p.getByText("Measure pivot refresh", { exact: true }).click();
      await b("Run pivot benchmark").click();
      await b("Cancel benchmark").click();
      await see("Benchmark cancelled");
      for (const rows of [50000, 100000]) {
        await p.getByLabel("Benchmark rows").selectOption(String(rows));
        await b("Run pivot benchmark").click();
        await p
          .getByText("Both totals verified", { exact: true })
          .waitFor({ timeout: 30000 });
        const runs = await p.locator("[data-pivot-run]").allInnerTexts();
        assert.equal(runs.length, 2);
        for (const [i, groups] of [8, 4096].entries()) {
          assert(
            runs[i].includes(
              rows +
                " rows · " +
                groups +
                " initial groups · " +
                groups / 2 +
                " refresh groups",
            ),
          );
          assert(runs[i].endsWith("total " + (rows + 1)));
          console.log(runs[i]);
        }
        const dl = p.waitForEvent("download");
        await b("Download results").click();
        if (process.env.DATTUM_OUTPUT)
          await (
            await dl
          ).saveAs(process.env.DATTUM_OUTPUT + "/pivot-" + rows + ".json");
        else await dl;
      }
      for (const rows of [50000, 100000]) {
        await b("Measure table with " + rows + " rows").click();
        const workload = p.getByRole("region", {
          name: "Worksheet table measurements",
        });
        await workload
          .getByText(rows + " formulas", { exact: false })
          .waitFor({ timeout: 60000 });
        const dl = p.waitForEvent("download");
        await b("Download table report").click();
        const report = JSON.parse(
          await readFile(await (await dl).path(), "utf8"),
        );
        assert.equal(report.rows, rows);
        assert.equal(report.total, rows * 6);
        assert.equal(report.createdSteps, 1);
        assert.equal(report.historyCells, rows);
        assert.equal(report.restored, true);
        assert.equal(report.appended, rows === 100000 ? "limit" : 10);
        console.log(JSON.stringify(report));
      }
      await exerciseTableFileMeasurements(p);
      const worksheet = p.getByRole("region", {
        name: "Worksheet pivot measurements",
      });
      for (const rows of [50000, 100000]) {
        await b("Measure pivot with " + rows + " rows").click();
        await worksheet
          .getByText(rows + " source records", { exact: false })
          .waitFor({ timeout: 60000 });
        const dl = p.waitForEvent("download");
        await b("Download pivot report").click();
        const file = await dl;
        const report = JSON.parse(await readFile(await file.path(), "utf8"));
        assert.equal(report.rows, rows);
        assert.equal(report.total, rows * 6);
        assert.equal(report.groups, 32);
        assert.equal(report.filtered, rows * 3);
        assert.equal(report.refreshed, rows * 3 + 6);
        assert.equal(report.contributors, rows / 2);
        assert.equal(report.references, rows * 4);
        assert.equal(report.last, rows);
        assert.equal(report.first, 1);
        assert.equal(report.staleChecks, 10000);
        assert(report.refused && report.retired);
        if (process.env.DATTUM_OUTPUT)
          await file.saveAs(
            process.env.DATTUM_OUTPUT + "/worksheet-pivot-" + rows + ".json",
          );
        console.log(JSON.stringify(report));
      }
      await exercisePivotMeasurements(p);
    } else {
      assert.equal(await b("Download results").count(), 0);
    }
    assert.deepEqual(errors, []);
  } finally {
    await browser.close();
  }
} finally {
  await server.close();
}

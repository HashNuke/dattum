import { readFile } from "node:fs/promises";
import assert from "node:assert/strict";
import type { Page } from "playwright";

/** Check each downloaded benchmark report only after the worker has
 * inspected and re-opened its own verified synthetic file. */
export async function exerciseTableFileMeasurements(p: Page) {
  const table = p.getByRole("region", { name: "Worksheet table measurements" });
  const choice = (name: string) =>
    table.getByRole("radio", { name, exact: true });
  const run = (rows: number) =>
    table
      .getByRole("button", {
        name: "Measure table with " + rows + " rows",
        exact: true,
      })
      .click();
  await choice("Strict XLSX").check();
  await run(100000);
  await table.getByRole("button", { name: "Cancel measurement" }).click();
  await table.getByText("Canceled", { exact: true }).waitFor();
  const save = table.getByRole("button", {
    name: "Download table report",
    exact: true,
  });
  assert.equal(await save.count(), 0);
  for (const rows of [50000, 100000]) {
    for (const name of ["Transitional", "Strict"]) {
      await choice(name + " XLSX").check();
      assert.equal(await save.count(), 0);
      await run(rows);
      await table
        .getByText(name + " XLSX · " + rows + " formulas", { exact: false })
        .waitFor({ timeout: 90000 });
      const [file] = await Promise.all([
        p.waitForEvent("download"),
        save.click(),
      ]);
      const report = JSON.parse(await readFile(await file.path(), "utf8"));
      assert.equal(report.scenario, "xlsx.table");
      assert.equal(report.dialect, name.toLowerCase());
      assert.equal(report.rows, rows);
      assert.equal(report.total, rows * 6 + 6);
      assert.equal(report.lastAmount, 12);
      assert.equal(report.formulas, rows);
      assert.equal(report.parts, 8);
      assert(report.fileBytes > 0);
      for (const time of [
        "setupMs",
        "writeMs",
        "inspectMs",
        "openMs",
        "checkMs",
      ])
        assert(Number.isFinite(report[time]) && report[time] >= 0);
      console.log(JSON.stringify(report));
    }
  }
  await choice("In memory").check();
  assert.equal(await save.count(), 0);
}

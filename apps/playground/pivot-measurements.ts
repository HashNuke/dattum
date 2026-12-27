import { readFile } from "node:fs/promises";
import assert from "node:assert/strict";
import type { Page } from "playwright";

/** A refusal at excessive size has no bytes or write time. Keep that
 * evidence separate from completed native writes in the downloaded JSON. */
export async function exercisePivotMeasurements(p: Page) {
  const panel = p.getByRole("region", { name: "Worksheet pivot measurements" });
  const choice = (name: string) =>
    panel.getByRole("radio", { name, exact: true });
  const run = (rows: number) =>
    panel
      .getByRole("button", {
        name: "Measure pivot with " + rows + " rows",
        exact: true,
      })
      .click();
  const save = panel.getByRole("button", { name: "Download pivot report" });
  await choice("Strict XLSX").check();
  await run(100000);
  await panel.getByRole("button", { name: "Cancel measurement" }).click();
  await panel.getByText("Canceled", { exact: true }).waitFor();
  for (const name of ["Transitional", "Strict"]) {
    await choice(name + " XLSX").check();
    for (const rows of [10000, 50000, 100000]) {
      await run(rows);
      await save.waitFor({ timeout: 30000 });
      const [file] = await Promise.all([
        p.waitForEvent("download"),
        save.click(),
      ]);
      const report = JSON.parse(await readFile(await file.path(), "utf8"));
      assert.equal(report.rows, rows);
      assert.equal(report.version, 1);
      assert.equal(report.cells, rows * 5);
      assert.equal(report.dialect, name.toLowerCase());
      if (rows === 10000) {
        assert.equal(report.scenario, "xlsx.pivot");
        assert.equal(report.total, 60006);
        assert.equal(report.lastAmount, 12);
        assert.equal(report.parts, 15);
        assert.equal(report.groups, 32);
        assert(report.fileBytes > 0);
        for (const phase of [
          "setupMs",
          "writeMs",
          "inspectMs",
          "openMs",
          "checkMs",
        ])
          assert(Number.isFinite(report[phase]) && report[phase] >= 0);
      } else {
        assert.equal(report.scenario, "xlsx.pivot-limit");
        assert.equal(report.limit, 50000);
        assert(Number.isFinite(report.refusalMs) && report.refusalMs >= 0);
        assert.equal(report.fileBytes, undefined);
        assert.equal(report.writeMs, undefined);
        assert.match(
          await panel.getByRole("status").innerText(),
          /export refused/i,
        );
      }
      console.log(JSON.stringify(report));
    }
  }
  await choice("In memory").check();
  assert.equal(await save.count(), 0);
}

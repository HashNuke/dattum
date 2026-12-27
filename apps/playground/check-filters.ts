import { startExample } from "./example-mode.js";
import { chromium } from "playwright";
import { preview } from "vite";
import assert from "node:assert/strict";
const { measure } = startExample("filters");
const server = await preview({
  root: "apps/playground",
  preview: { host: "127.0.0.1", port: 43142 },
});
try {
  const browser = await chromium.launch({
    executablePath: process.env.DATTUM_CHROMIUM,
  });
  try {
    const p = await browser.newPage();
    const errors: Error[] = [];
    p.on("pageerror", (e) => errors.push(e));
    p.setDefaultTimeout(2500);
    await p.goto(server.resolvedUrls!.local[0] + "demos/filters/");
    const click = (name: string) =>
      p.getByRole("button", { name, exact: true }).click();
    await p.getByText("Developer details", { exact: true }).click();
    for (const mode of ["Worksheet", "Strict records", "Text records"]) {
      await p.getByLabel("Source type").selectOption(mode);
      await click("Filter Item");
      await p.getByLabel("Condition").selectOption("contains");
      await p.getByLabel("Filter value").fill("tea");
      await p.keyboard.press("Enter");
      await p.getByText("2 of 4 rows", { exact: true }).waitFor();
      await p.keyboard.press("Escape");
      await click("Sort Stock");
      const first = p.locator("tbody td").first();
      await first.dblclick();
      await p.locator("td textarea").fill("Juice");
      await p.locator("tbody td").nth(1).click();
      assert(
        await p
          .locator("td textarea")
          .evaluate((el) => document.activeElement === el),
      );
      await p.keyboard.press("Enter");
      await p.getByText("1 of 4 rows", { exact: true }).waitFor();
      await click("Clear filters");
      await p.getByText("4 of 4 rows", { exact: true }).waitFor();
    }
    await p.locator("tbody td").first().dblclick();
    await click("Reset");
    await p.locator("tbody td").first().waitFor();
    if (measure) {
      for (const size of [50000, 100000]) {
        await click("Measure " + size + " rows");
        await p.getByText(size / 4 + " matches", { exact: false }).waitFor();
        console.log(await p.locator("output").first().innerText());
        await click("Measure list with " + size + " rows");
        const summary = p.getByLabel("Worksheet list measurements");
        await summary
          .getByText(size / 4 + " matching rows", { exact: false })
          .waitFor({ timeout: 30000 });
        const download = p.waitForEvent("download");
        await click("Download list report");
        const file = await download;
        const fs = await import("node:fs/promises");
        const report = JSON.parse(await fs.readFile(await file.path(), "utf8"));
        assert.equal(report.rows, size);
        assert.equal(report.firstId, String(size));
        assert.equal(report.copiedCells, 75);
        assert.equal(report.afterEdit, size / 4 - 1);
        assert.equal(report.restored, size / 4);
        assert.equal(report.closed, true);
        assert.equal(report.environment.target, "browser");
        console.log(JSON.stringify(report));
      }
    } else {
      assert.equal(
        await p.getByRole("button", { name: "Download list report" }).count(),
        0,
      );
    }
    assert.deepEqual(errors, []);
  } finally {
    await browser.close();
  }
} finally {
  await server.close();
}

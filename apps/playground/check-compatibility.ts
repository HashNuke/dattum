import assert from "node:assert/strict";
import { chromium } from "playwright";
import { preview } from "vite";
import { baseline, inventoryReport } from "./inventory/external/summary.js";
import { readFileSync } from "node:fs";

const server = process.env.DATTAM_URL
  ? undefined
  : await preview({
      root: "apps/playground",
      preview: { host: "127.0.0.1", port: 43127 },
    });
try {
  const browser = await chromium.launch({
    executablePath: process.env.DATTAM_CHROMIUM,
  });
  try {
    const page = await browser.newPage();
    const errors: Error[] = [];
    page.on("pageerror", (err) => errors.push(err));
    page.setDefaultTimeout(5000);
    await page.goto(
      new URL(
        "demos/benchmarks/",
        process.env.DATTAM_URL ?? server!.resolvedUrls!.local[0],
      ).href,
    );
    const tab = page.getByRole("button", {
      name: "Excel compatibility",
      exact: true,
    });
    await tab.press("Enter");
    await page.context().setOffline(true);
    const panel = page.getByRole("region", { name: "Excel formula tests" });
    await panel.getByText("102,516", { exact: true }).first().waitFor();
    assert.ok(
      await panel.evaluate(
        (n) => n.querySelector("table")!.clientWidth > n.clientWidth * 0.85,
      ),
      "The results table needs the full benchmark width",
    );
    assert.match(await panel.innerText(), /1,796/);
    const suite = panel.getByLabel("Test suite", { exact: true });
    await suite.selectOption("poi");
    assert.match(await panel.innerText(), /3,178/);
    await panel.getByText("Why cases are excluded", { exact: true }).click();
    assert.match(await panel.innerText(), /Unstable Excel result/);
    assert.doesNotMatch(await panel.innerText(), /72,678/);
    const opener = panel.getByRole("button", { name: "Open summary" });
    const load = async (text: string) => {
      const [chooser] = await Promise.all([
        page.waitForEvent("filechooser"),
        opener.press("Enter"),
      ]);
      await chooser.setFiles({
        name: "local.json",
        mimeType: "application/json",
        buffer: Buffer.from(text),
      });
    };
    const focused = () => opener.evaluate((n) => document.activeElement === n);
    const sample = inventoryReport(
      baseline.filter(
        (s) => s.name === "ironcalc-unit" || s.name === "gnumeric",
      ),
      { revision: "a".repeat(40), dirty: false, lockHash: "c".repeat(64) },
    );
    const focusStates = [];
    for (const text of [
      '{"private":"incomplete"',
      JSON.stringify({ ...sample, version: 0 }),
      " ".repeat(2 * 1024 * 1024 + 1),
    ]) {
      await load(text);
      await panel.getByRole("alert").waitFor();
      focusStates.push(await focused());
      assert.doesNotMatch(await panel.innerText(), /private/);
      await load(JSON.stringify(sample));
      await panel.getByText(/Historical build/).waitFor();
      await panel.getByRole("alert").waitFor({ state: "detached" });
      focusStates.push(await focused());
      assert.match(await panel.innerText(), /1,767/);
      assert.doesNotMatch(await panel.innerText(), /3,178/);
    }
    await panel.getByText("Run the inventory locally", { exact: true }).click();
    const command = await panel.locator("code").innerText();
    if (process.env.DATTAM_GRID_REPORT) {
      await load(readFileSync(process.env.DATTAM_GRID_REPORT, "utf8"));
      await panel.getByText("102,516", { exact: true }).first().waitFor();
      assert.ok(
        await panel.evaluate(
          (n) => n.querySelector("table")!.clientWidth > n.clientWidth * 0.85,
        ),
        "The results table needs the full benchmark width",
      );
    }
    await panel.getByRole("button", { name: "Show reference" }).click();
    await panel.getByText("102,516", { exact: true }).first().waitFor();
    assert.ok(
      await panel.evaluate(
        (n) => n.querySelector("table")!.clientWidth > n.clientWidth * 0.85,
      ),
      "The results table needs the full benchmark width",
    );
    focusStates.push(await focused());
    assert.match(command, /inventory gnumeric ironcalc-unit$/);
    assert.deepEqual(focusStates, Array(7).fill(true));
    await page.setViewportSize({ width: 375, height: 760 });
    assert.ok(
      await panel.evaluate(
        (n) =>
          n.getBoundingClientRect().right <= innerWidth + 1 &&
          n.scrollWidth <= n.clientWidth + 1,
      ),
    );
    assert.deepEqual(errors, []);
    console.log(
      "Offline GRID input inventory, filters, report validation and recovery passed",
    );
  } finally {
    await browser.close();
  }
} finally {
  await server?.close();
}

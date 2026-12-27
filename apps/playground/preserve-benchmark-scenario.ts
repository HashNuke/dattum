import { readFile } from "node:fs/promises";
import assert from "node:assert/strict";
import type { Browser } from "playwright";
import type {
  CopyWorkload,
  PreservationReport,
} from "./src/bench/preserve-files.js";
import type { Environment } from "./src/bench/runner.js";

export async function exercisePreservationBenchmark(
  browser: Browser,
  base: string,
  rows: 200 | 50000 | 100000 = 200,
  kind: CopyWorkload = "formulas",
  cancel = false,
) {
  const page = await browser.newPage({
    viewport: { width: 1250, height: 800 },
  });
  page.setDefaultTimeout(75000);
  const errors: Error[] = [],
    requests: string[] = [];
  page.on("pageerror", (error) => errors.push(error));
  try {
    await page.goto(new URL("demos/benchmarks/", base).href);
    await page
      .getByRole("button", { name: "Large sheets", exact: true })
      .click({ timeout: 5000 });
    await page
      .getByText("Measure edited XLSX copies", { exact: true })
      .click({ timeout: 5000 });
    const panel = page.getByRole("group", { name: "Edited XLSX benchmark" });
    const run = panel.getByRole("button", { name: "Run file benchmark" });
    const message = panel.getByRole("status");
    await message
      .getByText("Ready for offline runs.")
      .waitFor({ timeout: 12000 });
    page.on("request", (r) => {
      if (/^https?:/.test(r.url())) requests.push(r.url());
    });
    await page.context().setOffline(true);
    const choose = async (n: number, workload: CopyWorkload) => {
      await panel.getByLabel("XLSX rows").selectOption(String(n));
      await panel.getByLabel("Result cells").selectOption(workload);
    };
    if (cancel) {
      await choose(rows, "formulas");
      assert.equal(
        await panel.getByLabel("XLSX rows").inputValue(),
        String(rows),
      );
      if (rows === 200) {
        // A small copy can finish between two Playwright calls. Cancel in the
        // page as soon as the control mounts, before the next worker message.
        await panel.evaluate((group) => {
          const observer = new MutationObserver(() => {
            const cancel = Array.from(group.querySelectorAll("button")).find(
              (button) => button.textContent === "Cancel file benchmark",
            );
            if (!cancel) return;
            observer.disconnect();
            cancel.click();
          });
          observer.observe(group, { childList: true, subtree: true });
        });
      }
      await run.click();
      if (rows !== 200) {
        await message.getByText("Checking the first row…").waitFor();
        await panel
          .getByRole("button", { name: "Cancel file benchmark" })
          .click();
      }
      await message.getByText("Cancelled. Run again to start fresh.").waitFor();
      assert.equal(await panel.getByRole("table").count(), 0);
    }
    await choose(rows, kind);
    await run.click();
    await message
      .getByText(/Both edits verified|File benchmark failed/)
      .waitFor({ timeout: 210000 });
    assert.match(await message.innerText(), /Both edits verified/);
    const table = panel.getByRole("table");
    await table.getByText("B1", { exact: true }).waitFor();
    await table.getByText("B" + rows, { exact: true }).waitFor();
    const [file] = await Promise.all([
      page.waitForEvent("download"),
      panel.getByRole("button", { name: "Download file report" }).click(),
    ]);
    const report = JSON.parse(
      await readFile(await file.path(), "utf8"),
    ) as PreservationReport & { environment: Environment };
    assert.equal(report.scenario, "xlsx.preserve");
    assert.equal(report.rows, rows);
    assert.equal(report.kind, kind);
    assert.equal(report.formulaCells, kind === "formulas" ? rows : 0);
    assert.deepEqual(
      report.runs.map((r) => r.cell),
      ["B1", "B" + rows],
    );
    for (const r of report.runs) {
      assert.equal(r.removedCaches, report.formulaCells);
      assert.equal(r.changedParts + r.retainedParts, 7);
      assert.equal(
        r.retainedArchiveBytes,
        report.inputBytes + r.candidateBytes,
      );
      for (const value of [
        r.decodeMs,
        r.compareMs,
        r.rewriteMs,
        r.verifyMs,
        r.prepareMs,
        r.deliveryMs,
      ])
        assert(Number.isFinite(value) && value >= 0);
      if (rows === 50000) assert(r.prepareMs < 60000);
    }
    // Keep the last edit and its timings visible on phones as well.
    await page.setViewportSize({ width: 375, height: 812 });
    assert(
      await table.evaluate(
        (el) => el.clientWidth <= el.parentElement!.clientWidth,
      ),
      "Both results fit at phone width",
    );
    assert(
      await panel
        .getByLabel("Result cells")
        .evaluate((el) => el.clientWidth >= 240),
      "Workload choice fits on a phone",
    );
    assert.deepEqual(errors, []);
    assert.deepEqual(requests, []);
    return report;
  } finally {
    await page.close();
  }
}

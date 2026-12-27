import { inspectCalc, sampleCalc } from "./check-calc-evidence.js";
import assert from "node:assert/strict";
import {
  aggregate,
  unavailable,
  countCases,
  type Check,
} from "./inventory/external/assertions.js";
import { chromium } from "playwright";
import { preview } from "vite";
import {
  baseline,
  inventoryReport,
  replayReport,
  parseSummary,
} from "./inventory/external/summary.js";
import {
  parseSourceReport,
  sourceReport,
  summarizePairs,
} from "./inventory/external/source-summary.js";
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
    if (process.env.DATTAM_GRID_SAMPLE) {
      const recorded = page.getByRole("button", { name: "View recorded run" });
      const expected = parseSummary(
        readFileSync(process.env.DATTAM_GRID_SAMPLE, "utf8"),
      );
      const received = page.waitForResponse((r) =>
        r.url().endsWith("/demos/benchmarks/recorded.json"),
      );
      await recorded.press("Enter");
      assert.deepEqual(await (await received).json(), expected);
      const summary = page.getByRole("table", { name: "Formula results" });
      await summary.waitFor();
      assert.equal(
        await summary.locator("tbody tr").count(),
        expected.suites.length,
      );
      assert.ok(
        await page
          .getByRole("button", { name: "Open summary" })
          .evaluate((n) => n === document.activeElement),
        "Keep focus in the results toolbar",
      );
      await page.getByRole("button", { name: "Show reference" }).click();
      await summary.waitFor({ state: "detached" });
      // The response can arrive long after the keyboard user moved on.
      const license = page.getByRole("link", {
        name: "CC BY 4.0",
        exact: true,
      });
      await page.route(
        "**/demos/benchmarks/recorded.json",
        async (request) => {
          await license.focus();
          await request.continue();
        },
        { times: 1 },
      );
      await recorded.press("Enter");
      await summary.waitFor();
      assert.ok(
        await license.evaluate((n) => document.activeElement === n),
        "Do not steal focus on a late response",
      );
      await page.getByRole("button", { name: "Show reference" }).click();
      await summary.waitFor({ state: "detached" });
    }
    const pairs = page.getByRole("table", {
      name: "Original and resaved workbooks",
    });
    if (process.env.DATTAM_SOURCES_SAMPLE) {
      const recorded = page.getByRole("button", { name: "Compare originals" });
      const expected = parseSourceReport(
        readFileSync(process.env.DATTAM_SOURCES_SAMPLE, "utf8"),
      );
      const received = page.waitForResponse((r) =>
        r.url().endsWith("/demos/benchmarks/sources.json"),
      );
      if (process.env.DATTAM_GRID_SAMPLE) {
        await page.route(
          "**/demos/benchmarks/sources.json",
          async (request) => {
            await page
              .getByRole("button", { name: "View recorded run" })
              .focus();
            await request.continue();
          },
          { times: 1 },
        );
      }
      await recorded.press("Enter");
      assert.deepEqual(await (await received).json(), expected);
      await pairs.waitFor();
      const groups = expected.suites.reduce(
        (n, s) => n + new Set(s.pairs.map((row) => row.kind)).size,
        0,
      );
      assert.equal(await pairs.locator("tbody tr").count(), groups);
      assert.ok(
        await page
          .getByRole("button", { name: "Open summary" })
          .evaluate((n) => n === document.activeElement),
      );
      await page.getByRole("button", { name: "Show reference" }).click();
      await pairs.waitFor({ state: "detached" });
    } else {
      assert.equal(
        await page.getByRole("button", { name: "Compare originals" }).count(),
        0,
      );
    }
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
    // Small synthetic partition for the ordinary offline npm walkthrough.
    const fp = baseline.find((s) => s.name === "fast-formula-parser")!;
    const metrics = {
      ...fp,
      loads: { loaded: 4, unsupported: 6 },
      warnings: 1,
      blocked: 0,
      failedSkips: 3,
      changed: 1470,
      file: { exact: 2, tolerance: 1, load: 1462 },
      engine: { exact: 4, tolerance: 1, unsupported: 1460 },
      functions: [
        {
          name: "SUM",
          eligible: 3,
          file: { exact: 2, tolerance: 1 },
          engine: { exact: 2, tolerance: 1 },
        },
        {
          name: "IF",
          eligible: 1462,
          file: { load: 1462 },
          engine: { exact: 2, unsupported: 1460 },
        },
      ],
    };
    const observed = replayReport([metrics], sample.build, {
      node: "v26.1.0",
      platform: "linux",
      arch: "x64",
      cpus: 4,
      memoryMiB: 4096,
      started: "2026-01-01T22:00:00.000Z",
      elapsedMs: 2400,
    });
    await load(JSON.stringify(observed));
    const table = panel.getByRole("table", { name: "Formula results" });
    await table.waitFor();
    assert.match(await table.innerText(), /0.14%/);
    const route = panel.getByLabel("Calculation input");
    const tag = panel.getByLabel("Function tag");
    const header = await Promise.all(
      [suite, tag, route].map((el) => el.boundingBox()),
    );
    assert.ok(
      header.every((pos) => pos && Math.abs(pos.y - header[0]!.y) < 2),
      "Align the three selectors at desktop width",
    );
    await tag.selectOption("SUM");
    assert.match(await table.innerText(), /66.67%/);
    await tag.selectOption("IF");
    assert.match(await table.innerText(), /0.00%/);
    await route.selectOption("engine");
    assert.match(await table.innerText(), /0.14%/);
    await panel.getByText("Result details", { exact: true }).click();
    assert.match(await panel.innerText(), /Unsupported formula/);
    await load(
      JSON.stringify({
        ...observed,
        suites: [{ ...metrics, engine: { exact: 0 } }],
      }),
    );
    await panel.getByRole("alert").waitFor();
    assert.equal(await route.inputValue(), "engine");
    assert.equal(await tag.inputValue(), "IF");
    assert.match(await table.innerText(), /0.14%/);
    await load(JSON.stringify(observed));
    await panel.getByRole("alert").waitFor({ state: "detached" });
    assert.equal(await route.inputValue(), "file");
    assert.equal(await tag.inputValue(), "");
    await panel.getByText("Run details", { exact: true }).click();
    assert.match(await panel.innerText(), /1,470/);
    if (process.env.DATTAM_GRID_REPLAY) {
      const recorded = readFileSync(process.env.DATTAM_GRID_REPLAY, "utf8");
      const source = parseSummary(recorded);
      if (source.mode !== "replay") throw Error("Expected a replay summary");
      await load(recorded);
      const first = source.suites[0];
      await panel
        .getByText(source.environment.started)
        .waitFor({ state: "attached" });
      assert.equal(
        await table.locator("tbody tr").count(),
        source.suites.length,
      );
      await suite.selectOption(first.name);
      assert.equal(await table.locator("tbody tr").count(), 1);
      assert.ok(
        (await table.innerText()).includes(
          first.eligible.toLocaleString("en-US"),
        ),
      );
      await suite.selectOption("");
      await route.selectOption("engine");
      const name = first.functions[0].name;
      await tag.selectOption(name);
      const n = source.suites.reduce(
        (s, row) =>
          s + (row.functions.find((f) => f.name === name)?.engine.exact ?? 0),
        0,
      );
      assert.match(
        await panel.locator(".formula-total").innerText(),
        new RegExp(n.toLocaleString("en-US") + " exact"),
      );
    }
    await page.setViewportSize({ width: 375, height: 760 });
    assert.ok(
      await panel.evaluate(
        (n) =>
          n.scrollWidth <= n.clientWidth + 1 &&
          n.getBoundingClientRect().right <= innerWidth + 1,
      ),
    );
    await page.setViewportSize({ width: 1280, height: 800 });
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
    const sources = sourceReport(
      [
        summarizePairs("gnumeric", [
          ...Array(11).fill({
            kind: "xls",
            original: "outside",
            saved: "warnings",
            noEligible: false,
          }),
          {
            kind: "xlsx",
            original: "loaded",
            saved: "unsupported",
            noEligible: false,
          },
          ...Array(2).fill({
            kind: "xlsx",
            original: "restricted-warnings",
            saved: "loaded",
            noEligible: false,
          }),
        ]),
        summarizePairs(
          "fast-formula-parser",
          Array(10).fill({
            kind: "generated",
            original: "outside",
            saved: "loaded",
            noEligible: false,
          }),
        ),
      ],
      sample.build,
    );
    await load(JSON.stringify(sources));
    await pairs.waitFor();
    assert.equal(await pairs.locator("tbody tr").count(), 3);
    assert.match(await panel.innerText(), /3 of 3 original XLSX files opened/);
    assert.match(await panel.innerText(), /2 of 3 Excel copies opened/);
    await suite.selectOption("fast-formula-parser");
    assert.equal(await pairs.locator("tbody tr").count(), 1);
    assert.match(await panel.innerText(), /generated from/i);
    assert.doesNotMatch(await panel.innerText(), /3 of 3 original/);
    await suite.selectOption("gnumeric");
    await panel.getByText("Import outcomes", { exact: true }).click();
    const breakdown = panel.getByRole("table", {
      name: "Paired reader outcomes",
    });
    await breakdown.waitFor();
    assert.ok(
      await breakdown
        .getByRole("columnheader", { name: "Files" })
        .evaluate((n) => {
          const range = document.createRange();
          range.selectNodeContents(n);
          return range.getClientRects().length === 1;
        }),
      "Keep the count heading readable on phones",
    );
    assert.match(await breakdown.innerText(), /Restricted with warnings/);
    assert.ok(
      await panel.evaluate(
        (n) =>
          n.scrollWidth <= n.clientWidth + 1 &&
          n.getBoundingClientRect().right <= innerWidth + 1,
      ),
    );
    await load(JSON.stringify({ ...sources, formula: "private" }));
    await panel.getByRole("alert").waitFor();
    assert.equal(await suite.inputValue(), "gnumeric");
    assert.equal(await pairs.locator("tbody tr").count(), 2);
    assert.doesNotMatch(await panel.innerText(), /private/);
    await panel.getByRole("button", { name: "Show reference" }).click();
    await pairs.waitFor({ state: "detached" });
    for (const name of ["libreoffice", "univer"] as const) {
      const fods = name === "libreoffice";
      const other = summarizePairs(
        name,
        Array.from({ length: fods ? 514 : 474 }, (_, i) => ({
          kind: fods ? "fods" : "generated",
          original: "outside",
          saved: "unsupported",
          noEligible: i < (fods ? 33 : 25),
        })),
      );
      await load(
        JSON.stringify(sourceReport([sources.suites[1], other], sample.build)),
      );
      await pairs
        .getByText(fods ? "LibreOffice Calc" : "Univer", { exact: false })
        .first()
        .waitFor();
      const scope = await panel.locator(".formula-note").first().innerText();
      assert.match(
        scope,
        fods ? /514 Flat OpenDocument/ : /484 workbooks generated/,
      );
      assert.doesNotMatch(scope, /no original workbook|JavaScript/);
    }
    await panel.getByRole("button", { name: "Show reference" }).click();
    await pairs.waitFor({ state: "detached" });
    const observation: Check = {
      source: "cache",
      formula: "same",
      inputs: "same",
      array: "none",
      literal: "none",
      history: "exact",
      excel: "exact",
      native: "unsupported",
      converted: "unsupported",
      convertedExcel: "unsupported",
    };
    const withEvidence = sourceReport(
      [
        {
          ...sources.suites[0],
          assertions: aggregate([
            ...Array.from({ length: 11 }, (_, i) =>
              unavailable("xls", i === 10 ? 114 : 120),
            ),
            ...Array.from({ length: 3 }, (_, i) => ({
              kind: "xlsx" as const,
              extra: 0,
              buckets: countCases(Array(i === 2 ? 246 : 200).fill(observation)),
            })),
          ]),
        },
        {
          ...sources.suites[1],
          assertions: aggregate(
            Array.from({ length: 10 }, (_, i) =>
              unavailable("generated", i === 9 ? 115 : 150),
            ),
          ),
        },
      ],
      sample.build,
    );
    await load(JSON.stringify(withEvidence));
    const evidence = panel.getByRole("table", {
      name: "Source formula comparisons",
    });
    const answers = panel.getByLabel("Compare answers", { exact: true });
    await evidence.waitFor();
    await page.setViewportSize({ width: 1240, height: 800 });
    assert.ok(
      await evidence.evaluate(
        (n) =>
          n.parentElement!.clientWidth >
            n.closest(".formula-checks")!.clientWidth * 0.85 &&
          n.parentElement!.scrollWidth <= n.parentElement!.clientWidth + 1,
      ),
      "Use the full formula results width and keep the unscored column visible",
    );
    await page.setViewportSize({ width: 375, height: 760 });
    assert.equal(await answers.inputValue(), "excel");
    assert.match(await evidence.innerText(), /646/);
    assert.match(await panel.innerText(), /3,425/);
    await answers.selectOption("native");
    assert.match(await evidence.innerText(), /0\s+0\s+0\s+646/);
    await panel.getByText("Formula details", { exact: true }).click();
    assert.match(await panel.innerText(), /Unsupported formula/);
    await suite.selectOption("fast-formula-parser");
    await evidence.waitFor({ state: "detached" });
    assert.match(await panel.innerText(), /1,465/);
    await suite.selectOption("gnumeric");
    await evidence.waitFor();
    assert.match(await panel.innerText(), /1,960/);
    if (!(await panel.locator("code").isVisible())) {
      await panel
        .getByText("Check original files locally", { exact: true })
        .click();
    }
    assert.match(await panel.innerText(), /sources gnumeric --assertions/);
    assert.ok(
      await panel.evaluate(
        (n) =>
          n.scrollWidth <= n.clientWidth + 1 &&
          n.getBoundingClientRect().right <= innerWidth + 1,
      ),
    );
    await load(
      JSON.stringify(
        sourceReport([...withEvidence.suites, sampleCalc()], sample.build),
      ),
    );
    await inspectCalc(page, panel, true);
    await load(
      JSON.stringify(
        sourceReport([withEvidence.suites[1], sampleCalc()], sample.build),
      ),
    );
    await panel.getByRole("region", { name: "Calc expectations" }).waitFor();
    assert.doesNotMatch(
      await panel.innerText(),
      /no direct formula comparison/,
    );
    await panel.getByText("Case details", { exact: true }).click();
    assert.match(await panel.innerText(), /Interrupted cases.*20/);
    if (process.env.DATTAM_SOURCES_SAMPLE) {
      const recorded = readFileSync(process.env.DATTAM_SOURCES_SAMPLE, "utf8");
      const source = parseSourceReport(recorded);
      if (
        source.suites.some((s) => s.flat) &&
        source.suites.some((s) => s.name === "gnumeric")
      ) {
        await load(recorded);
        await inspectCalc(page, panel, false);
      }
    }
    await load(JSON.stringify(sources));
    await evidence.waitFor({ state: "detached" });
    assert.equal(await answers.count(), 0);
    await panel.getByRole("button", { name: "Show reference" }).click();
    assert.deepEqual(errors, []);
    console.log(
      "Offline GRID inventory, formula measurements, tag and suite filters, report validation and recovery passed",
    );
  } finally {
    await browser.close();
  }
} finally {
  await server?.close();
}

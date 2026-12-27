import { startExample } from "./example-mode.js";
import assert from "node:assert/strict";
import { chromium } from "playwright";
import { preview } from "vite";
const { measure } = startExample("formulas");
const server = await preview({
  root: "apps/playground",
  preview: { host: "127.0.0.1", port: 43129 },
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
    await p.goto(server.resolvedUrls!.local[0]);
    const b = (name: string) => p.getByRole("button", { name, exact: true });
    const see = (text: string) =>
      p.getByText(text, { exact: true }).first().waitFor();
    await p
      .getByRole("link", { name: "Calculate a sales total", exact: true })
      .click();
    const formula = p.getByLabel("Formula source", { exact: true });
    await formula.fill("=C2*D2+3");
    await b("Preview formula").click();
    await see("E2 would show 12. References C2, D2.");
    await see("E2 · 9");
    const desktop = p.viewportSize()!;
    const literal = "A".repeat(250);
    await formula.fill('="' + literal + '"');
    await b("Preview formula").click();
    await see("E2 would show " + literal + ".");
    for (const viewport of [{ width: 375, height: 720 }, desktop]) {
      await p.setViewportSize(viewport);
      assert.equal(
        await p.evaluate(() => document.documentElement.scrollWidth),
        viewport.width,
        "Long preview widens the page",
      );
    }
    await formula.fill("=1+");
    await b("Preview formula").click();
    await p
      .getByRole("alert")
      .filter({ hasText: "Check the formula and try again." })
      .waitFor();
    await formula.fill("=C2*D2+3");
    await b("Save formula").click();
    await see("E2 · 12");
    await b("Set C2 to 4").click();
    await see("E2 · 21");
    await b("Reset formulas").click();
    await see("E2 · 9");
    await p.getByText("Developer details", { exact: true }).click();
    await b("Reference edits").click();
    await b("Insert before row 5").click();
    await see("Summary!A1 =SUM(Sales!B2:B10) → Summary!A1 =SUM(Sales!B2:B11)");
    await b("Commit changes").click();
    await see("Sales!D9");
    await b("Undo changes").click();
    await see("Sales!D8");
    await b("Redo changes").click();
    await see("Sales!D9");
    await b("Reset formulas").click();
    await b("Insert before column B").click();
    await see("Sales!D2 =$B$5+B5 → Sales!E2 =$C$5+C5");
    await b("Cancel preview").click();
    await see("Cancelled");
    await p.getByLabel("Protect D2").check();
    await b("Retarget B5 to C5").click();
    await see("Protected reference");
    await p.getByLabel("Protect D2").uncheck();
    await b("Retarget B5 to C5").click();
    await b("Change A1").click();
    await b("Commit changes").click();
    await see("Stale revision");
    await b("Retarget B5 to C5").click();
    await b("Commit changes").click();
    await see("=$C$5+C5");
    if (measure) {
      for (const n of ["50000", "100000"]) {
        await p.getByLabel("Formula rows").selectOption(n);
        await p.getByLabel("Formula workload").selectOption("insert");
        await b("Run calculation").click();
        const report = p.locator(
          '[data-scenario="formula.insert"][data-size="' + n + '"]',
        );
        await report.waitFor({ timeout: 30000 });
        console.log(await report.innerText());
      }
    }
    await b("Dependencies").click();
    await see("4 occurrences · 3 owners");
    assert.equal(await p.locator("[data-owner]").count(), 3);
    await b("Column B").click();
    await p.getByLabel("Include downstream").check();
    await see("5 occurrences · 4 owners");
    await b("B2:B10").click();
    await b("Observe B5").click();
    await see("6 occurrences · 5 owners");
    await b("Calculation").click();
    await b("Dependencies").click();
    assert.equal(await p.getByLabel("Target area").inputValue(), "B2:B10");
    await see("6 occurrences · 5 owners");
    await b("Unresolved target").click();
    await see("Incomplete coverage");
    await b("Observe C5").click();
    await see("5 occurrences · 4 owners");
    await p.getByLabel("Target area").fill("bad");
    await p.setViewportSize({ width: 390, height: 844 });
    await p
      .getByLabel("Target area")
      .fill("(".repeat(110) + "A1" + ")".repeat(110));
    await b("Find dependents").click();
    assert.equal(
      await p.evaluate(() => document.documentElement.scrollWidth),
      390,
    );
    await p.setViewportSize({ width: 1280, height: 800 });
    await p.getByLabel("Target area").fill("bad");
    await b("Find dependents").click();
    await p.getByText(/Enter a cell, range/).waitFor();
    await b("B5").click();
    await see("5 occurrences · 4 owners");
    if (measure) {
      for (const n of ["50000", "100000"]) {
        await p.getByLabel("Formula rows").selectOption(n);
        await p.getByLabel("Formula workload").selectOption("lookup");
        await p.getByText(/Index timing excludes/).waitFor();
        await b("Run calculation").click();
        const output = p.locator(
          '[data-scenario="dependency.lookup"][data-size="' + n + '"]',
        );
        await output.waitFor({ timeout: 30000 });
        console.log(await output.innerText());
        await p.getByLabel("Formula workload").selectOption("trace");
        await b("Run calculation").click();
        const timings = p.locator(
          '[data-scenario="formula.trace"][data-size="' + n + '"]',
        );
        await timings.waitFor({ timeout: 30000 });
        const traceResult = await timings.innerText();
        assert.match(traceResult, /10000 formulas.*B1 restored to 2/);
        console.log(traceResult);
      }
    }
    await b("Calculation").click();
    await see("E2 · 9");
    await b("Set C2 to 4").click();
    await see("E2 · 18");
    await b("Introduce cycle").click();
    await see("E2 · #CYCLE!");
    await b("Undo").click();
    await see("E2 · 18");
    await b("Copy F2 down").click();
    await see("F3 · 4.5");
    const source = p.getByLabel("Formula source");
    assert.equal(await source.inputValue(), "=$C3*D$2");
    await source.fill("=1+");
    await b("Save formula").click();
    await p
      .getByRole("alert")
      .filter({ hasText: "supported formula" })
      .waitFor();
    await source.fill("=SUM(E2:E5)");
    await b("Save formula").click();
    await see("F3 · 49.5");
    await b("Reset formulas").click();
    await b("Calculation").click();
    await see("E2 · 9");
    await source.fill("=1+");
    await b("Reset formulas").click();
    assert.equal(await source.inputValue(), "=C2*D2");
    await p.locator("table.dattum td").nth(8).click();
    const field = p.getByLabel("Cell value");
    await field.fill("12");
    assert(await b("Save formula").isDisabled());
    assert(await b("Set C2 to 4").isDisabled());
    await field.press("Escape");
    await p.setViewportSize({ width: 390, height: 844 });
    await source.fill('="' + "x".repeat(800) + '"');
    await b("Save formula").click();
    assert.equal(
      await p.evaluate(() => document.documentElement.scrollWidth),
      390,
    );
    await b("Reset formulas").click();
    await p.setViewportSize({ width: 1280, height: 800 });
    if (measure) {
      await b("Run calculation").click();
      await b("Cancel calculation").click();
      await see("Cancelled");
      for (const rows of ["50000", "100000"])
        for (const mode of ["chain", "unary", "fanout", "independent"]) {
          await p.getByLabel("Formula rows").selectOption(rows);
          await p.getByLabel("Formula workload").selectOption(mode);
          await b("Run calculation").click();
          const report = p.locator(
            '[data-scenario="formula.' + mode + '"][data-size="' + rows + '"]',
          );
          await report.waitFor({ timeout: 30000 });
          if (mode === "unary")
            assert.match(
              await report.innerText(),
              new RegExp(rows + " evaluated · result 02"),
            );
          console.log(await report.innerText());
        }
      for (const rows of [50000, 100000]) {
        for (const operation of ["insert", "delete"]) {
          const remove = operation === "delete";
          const moved = remove ? rows - 2 : rows;
          const scenario = "worksheet." + operation;
          await p.getByLabel("Formula rows").selectOption(String(rows));
          await p
            .getByLabel("Formula workload")
            .selectOption(operation + "Pair");
          await b("Run calculation").click();
          const panel = p.locator(
            '[data-scenario="' + scenario + '"][data-size="' + rows + '"]',
          );
          await panel.waitFor({ timeout: 40000 });
          assert.match(
            await panel.innerText(),
            new RegExp(moved + " moved cells"),
          );
          const download = p.waitForEvent("download");
          await b("Download calculation").click();
          const file = await download;
          const fs = await import("node:fs/promises");
          const data = JSON.parse(await fs.readFile(await file.path(), "utf8"));
          assert.equal(data.scenario, scenario);
          assert.equal(data.moved, moved);
          assert.equal(data.formulas, 2);
          assert.equal(data.restored, (rows * (rows + 1)) / 2);
          if (remove) assert.equal(data.removed, 2);
          assert.equal(data.total, data.restored - (remove ? 5 : 0));
          assert.equal(data.recalculated, data.total + 7);
          assert.equal(data.steps, 1);
          assert.equal(data.environment.target, "browser");
          console.log(JSON.stringify(data));
        }
      }
    } else {
      assert.equal(await p.locator("[data-scenario][data-size]").count(), 0);
    }
    assert.deepEqual(errors, []);
  } finally {
    await browser.close();
  }
} finally {
  await server.close();
}

import { startExample } from "./example-mode.js";
import assert from "node:assert/strict";
import { chromium } from "playwright";
import { preview } from "vite";
const { measure } = startExample("formatting");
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
      .getByRole("link", { name: "Format percentages", exact: true })
      .click();
    async function roundtrip(system: string) {
      const download = p.waitForEvent("download");
      await b("Download formatted XLSX").click();
      const file = await download;
      if (process.env.DATTUM_OUTPUT)
        await file.saveAs(
          process.env.DATTUM_OUTPUT + "/numbers-" + system + ".xlsx",
        );
      await see("Reopened " + system + " · 12.5% · $1,234.50");
    }
    await p.context().setOffline(true);
    await roundtrip("1900");
    await see("12.5%");
    const fill = () =>
      p
        .locator('td[data-row="1"][data-column="0"]:visible')
        .evaluate((c) => getComputedStyle(c).backgroundColor);
    await b("Enable rules").click();
    assert.equal(await fill(), "rgb(198, 243, 226)");
    await b("Reverse priority").click();
    assert.equal(await fill(), "rgb(255, 225, 168)");
    await b("Stop after first match").click();
    await b("Set B4 to 2000").click();
    assert.equal(await fill(), "rgb(198, 243, 226)");
    await b("Download formatted XLSX").click();
    await see("Cannot export conditional rules");
    await b("Clear rules").click();
    await b("Reset sample").click();
    const select = p.getByRole("combobox", { name: "Number format" });
    const a = p.locator('td[data-row="1"][data-column="0"]:visible'),
      b2 = p.locator('td[data-row="1"][data-column="1"]:visible');
    await a.dragTo(b2);
    await see("Selected range · A2:B2");
    await p.getByText("Cell styles and layout", { exact: true }).click();
    await b("Merge cells").click();
    await see("Merge would discard data");
    await select.selectOption("0.0%");
    await see("123450.0%");
    await b("Reset sample").click();
    await select.selectOption("0.00");
    await see("0.13");
    await b("Undo").click();
    await see("12.5%");
    await b("Redo").click();
    await see("0.13");
    await b("Clear format").click();
    await see("0.125");
    await p.getByText("Test an unsupported format", { exact: true }).click();
    await b("Try unsupported code").click();
    await see("Unsupported number format");
    await p.getByText("Developer details", { exact: true }).click();
    await p
      .locator(".developer-details")
      .getByText(/^Revision [0-9]+$/)
      .waitFor();
    await p.getByLabel("Date system").selectOption("1904");
    await see("1904-01-01");
    await roundtrip("1904");
    await p.getByLabel("Cell value", { exact: true }).fill("0.5");
    await b("Apply").click();
    await see("50.0%");
    await p.getByText("Cell styles and layout", { exact: true }).click();
    await b("Bold").click();
    await b("Wrap").click();
    await b("Copy style").click();
    const blank = p.locator('td[data-row="5"][data-column="1"]:visible');
    await blank.click();
    await b("Paste style").click();
    assert.equal(
      await blank.evaluate((c) => getComputedStyle(c).fontWeight),
      "700",
    );
    assert.equal(await blank.innerText(), "");
    await b("Clear style").click();
    assert.notEqual(
      await blank.evaluate((c) => getComputedStyle(c).fontWeight),
      "700",
    );
    const start = p.locator('td[data-row="5"][data-column="0"]:visible'),
      end = p.locator('td[data-row="6"][data-column="1"]:visible');
    const c6 = p.locator('td[data-row="5"][data-column="2"]:visible'),
      d6 = p.locator('td[data-row="5"][data-column="3"]:visible');
    await c6.dragTo(d6);
    await b("Bold").click();
    await b("Wrap").click();
    await p.getByLabel("Alignment").selectOption("center");
    for (const [name, value] of [
      ["Fill", "#e5f0ff"],
      ["Border", "#225588"],
      ["Text", "#223344"],
    ]) {
      await p.getByLabel(name, { exact: true }).evaluate((input, value) => {
        Object.getOwnPropertyDescriptor(
          HTMLInputElement.prototype,
          "value",
        )!.set!.call(input, value);
        input.dispatchEvent(new Event("input", { bubbles: true }));
      }, value);
    }
    await start.dragTo(end);
    await b("Merge cells").click();
    assert.equal(await start.getAttribute("colspan"), "2");
    assert.equal(await end.count(), 0);
    await p.getByLabel("Stored width").selectOption("220");
    await b("Undo").click();
    await b("Redo").click();
    const styled = p.waitForEvent("download");
    await b("Download formatted XLSX").click();
    const artifact = await styled;
    if (process.env.DATTUM_OUTPUT)
      await artifact.saveAs(process.env.DATTUM_OUTPUT + "/styles.xlsx");
    await see("Reopened values only · inspect styles and layout in Calc");
    await b("Unmerge").click();
    await end.waitFor();
    if (measure) {
      for (const unique of [1, 32])
        for (const rows of ["50000", "100000"]) {
          await p.getByLabel("Style count").selectOption(String(unique));
          await p.getByLabel("Format rows").selectOption(rows);
          await b("Measure formatting").click();
          const report = p.locator('[data-formatted="' + rows + '"]');
          await report.waitFor({ timeout: 20000 });
          assert.match(await report.innerText(), /median row step/);
          assert((await report.innerText()).includes(unique + " visual style"));
          console.log(await report.innerText());
        }
      await b("Measure formatting").click();
      await b("Stop measurement").click();
      await see("Cancelled");
      // Existing editing and export above ran offline. The optional benchmark
      // fetches its own worker for the first time, then runs locally.
      await b("Measure clear with 50000 rows").click();
      await see("Measurement failed.");
      await p.context().setOffline(false);
      for (const rows of [50000, 100000]) {
        await b("Measure clear with " + rows + " rows").click();
        const panel = p.getByLabel("Worksheet clear measurements");
        await panel
          .getByText(rows + " cells cleared", { exact: false })
          .waitFor({ timeout: 40000 });
        const download = p.waitForEvent("download");
        await b("Download clear report").click();
        const file = await download;
        const fs = await import("node:fs/promises");
        const data = JSON.parse(await fs.readFile(await file.path(), "utf8"));
        assert.equal(data.cleared, rows);
        assert.equal(data.restored, rows);
        assert.equal(data.total, (rows * (rows + 1)) / 2);
        assert.equal(data.steps, 1);
        assert.equal(data.merges, 256);
        assert.equal(data.environment.target, "browser");
        console.log(JSON.stringify(data));
      }
      for (const rows of [50000, 100000]) {
        await b("Measure merge with " + rows + " rows").click();
        const panel = p.getByLabel("Worksheet merge measurements");
        await panel
          .getByText("65535 values removed", { exact: false })
          .waitFor({ timeout: 40000 });
        const [download] = await Promise.all([
          p.waitForEvent("download"),
          b("Download merge report").click(),
        ]);
        const fs = await import("node:fs/promises");
        const data = JSON.parse(
          await fs.readFile(await download.path(), "utf8"),
        );
        assert.equal(data.scenario, "worksheet.merge");
        assert.equal(data.range, "A" + (rows - 255) + ":IV" + rows);
        assert.equal(data.removed, 65535);
        assert.equal(data.restored, 65535);
        assert.equal(data.retained, rows - 255);
        assert.equal(data.steps, 1);
        assert.equal(data.revision, 3);
        assert.equal(data.environment.target, "browser");
        console.log(JSON.stringify(data));
      }
      for (const rows of [50000, 100000]) {
        await b("Measure sheets with " + rows + " rows").click();
        const panel = p.getByLabel("Worksheet sheets measurements");
        await panel
          .getByText("100 switches", { exact: false })
          .waitFor({ timeout: 40000 });
        const [download] = await Promise.all([
          p.waitForEvent("download"),
          b("Download sheets report").click(),
        ]);
        const fs = await import("node:fs/promises");
        const data = JSON.parse(
          await fs.readFile(await download.path(), "utf8"),
        );
        assert.equal(data.scenario, "worksheet.sheets");
        assert.equal(data.rows, rows);
        assert.equal(data.steps, 1);
        assert.equal(data.sheets, 3);
        assert.equal(data.selected, "A" + rows);
        assert.equal(data.switches, 100);
        assert.deepEqual(data.formulaResults, ["#REF!", 1, "#REF!", 1]);
        assert.equal(data.environment.target, "browser");
        console.log(JSON.stringify(data));
      }
      for (const rows of [50000, 100000]) {
        await b("Measure addresses with " + rows + " rows").click();
        const panel = p.getByLabel("Worksheet addresses measurements");
        await panel
          .getByText("200 jumps", { exact: false })
          .waitFor({ timeout: 40000 });
        const [download] = await Promise.all([
          p.waitForEvent("download"),
          b("Download addresses report").click(),
        ]);
        const fs = await import("node:fs/promises");
        const data = JSON.parse(
          await fs.readFile(await download.path(), "utf8"),
        );
        assert.equal(data.scenario, "worksheet.addresses");
        assert.equal(data.rows, rows);
        assert.equal(data.rounds, 6);
        assert.equal(data.direct.length, 6);
        assert.equal(data.box.length, 6);
        assert.equal(data.jumps, 200);
        assert.equal(data.changes, 0);
        assert.equal(data.reversed, 50);
        assert.equal(data.switches, 100);
        assert.equal(data.last, "XFD1048576");
        assert.equal(data.selected, "A2:B" + rows);
        assert.equal(data.environment.target, "browser");
        console.log(JSON.stringify(data));
      }
      for (const rows of [50000, 100000]) {
        await b("Measure changes with " + rows + " rows").click();
        const panel = p.getByLabel("Worksheet changes measurements");
        await panel
          .getByText(rows + 1 + " changed cells", { exact: false })
          .waitFor({ timeout: 40000 });
        const [download] = await Promise.all([
          p.waitForEvent("download"),
          b("Download changes report").click(),
        ]);
        const fs = await import("node:fs/promises");
        const data = JSON.parse(
          await fs.readFile(await download.path(), "utf8"),
        );
        assert.equal(data.scenario, "worksheet.changes");
        assert.equal(data.changed, rows + 1);
        assert.equal(data.details, 100);
        assert.equal(data.found, "Z" + rows);
        assert.equal(data.afterUndo, 1);
        assert.equal(data.afterRedo, 0);
        assert.equal(data.environment.target, "browser");
        console.log(JSON.stringify(data));
      }
    } else {
      assert.equal(
        await p.locator("[data-formatted]").getAttribute("data-formatted"),
        "0",
      );
    }
    assert.deepEqual(errors, []);
  } finally {
    await browser.close();
  }
} finally {
  await server.close();
}

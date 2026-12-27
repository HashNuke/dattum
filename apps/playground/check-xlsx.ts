import { checkWriterDialect } from "../../packages/xlsx/writer-contract.js";
import {
  inspectSource,
  cancelInspection,
  inspectCatalog,
  inspectAtScale,
} from "./inspect-scenario.js";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { join } from "node:path";
import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import { chromium } from "playwright";
import { preview } from "vite";

const server = process.env.DATTUM_URL
  ? undefined
  : await preview({
      root: "apps/playground",
      preview: { host: "127.0.0.1", port: 43127 },
    });
try {
  const browser = await chromium.launch({
    executablePath: process.env.DATTUM_CHROMIUM,
  });
  try {
    const page = await browser.newPage();
    page.setDefaultTimeout(5000);
    const requests: string[] = [];
    const errors: Error[] = [];
    page.on("pageerror", (error) => errors.push(error));
    const button = (name: string) =>
      page.getByRole("button", { name, exact: true });
    const open = (file: string) =>
      page.locator("input[type=file]").setInputFiles(file);
    const fixture = "packages/xlsx/fixtures/stock.xlsx";
    await page.goto(
      new URL(
        "demos/workbooks/",
        process.env.DATTUM_URL ?? server!.resolvedUrls!.local[0],
      ).href,
    );
    await page.getByText("Ready for offline use").waitFor();
    page.on("request", (r) => {
      if (/^https?:/.test(r.url())) requests.push(r.url());
    });
    await page.context().setOffline(true);
    await open("packages/xlsx/fixtures/calc-numbers.xlsx");
    for (const display of [
      "12.5%",
      "$1,234.50",
      "2024-03-01",
      "12:00:00",
      "45.25",
    ])
      await page.getByText(display, { exact: true }).first().waitFor();
    await button("Return to sample").click();
    await open(fixture);
    await button("Orders").waitFor();
    await page.getByText("Developer details", { exact: true }).click();
    await page.getByText("Fixture verification", { exact: true }).click();
    await page
      .getByText("Seven XML parts passed for edited-output.xlsx only.", {
        exact: true,
      })
      .waitFor();
    const target = page.getByLabel("Validation target");
    const declaration = page.getByLabel("Schema declaration");
    const result = page.getByRole("region", { name: "Schema example" });
    const check = () =>
      page.getByText("Seven XML parts passed for edited-output.xlsx only.", {
        exact: true,
      });
    const missing = () =>
      page.getByText("No validation recorded for this edition.", {
        exact: true,
      });
    await declaration.selectOption("ST_CellType");
    const dateType = result.getByText("d", { exact: true });
    assert.equal(await dateType.count(), 0);
    assert.match(await result.innerText(), /486 shared/);
    await target.selectOption("strict");
    await dateType.waitFor();
    assert.equal(await check().count(), 0);
    await missing().waitFor();
    await declaration.selectOption("CT_LegacyDrawing");
    await result
      .getByText("No declaration in Strict.", { exact: true })
      .waitFor();
    await target.selectOption("ecma");
    await check().waitFor();
    assert.match(
      await result.innerText(),
      /schemas.openxmlformats.org\/officeDocument\/2006\/relationships/,
    );
    await declaration.selectOption("CT_Cell");
    assert.match(await result.innerText(), /default n/);
    await result.getByText("Source archives", { exact: true }).click();
    for (const text of ["bd25da11", "1d489dc4", "42294159", "9d0bcad9"])
      assert.ok((await result.innerText()).includes(text));
    await result.getByText("Source archives", { exact: true }).click();
    const clauses = page.getByText("Standard clauses", { exact: true });
    await clauses.focus();
    await page.keyboard.press("Enter");
    const panel = page.getByRole("region", { name: "Source review" });
    const volume = panel.getByLabel("Standard part");
    const section = panel.getByRole("combobox", {
      name: "Clause",
      exact: true,
    });
    const item = panel.getByRole("combobox", {
      name: "Review entry",
      exact: true,
    });
    assert.equal(await volume.inputValue(), "3");
    await section.selectOption("9.4");
    await item.selectOption("MCE-050");
    assert.match(await panel.innerText(), /Page 28.*B2c/);
    assert.match(await panel.innerText(), /Paired reader examples/);
    assert.match(await panel.innerText(), /reader.test.ts -t MCE-050/);
    assert.match(await panel.innerText(), /selected branch/);
    await item.press("ArrowDown");
    assert.equal(await item.inputValue(), "MCE-051");
    for (const [clause, key, label, note, linked] of [
      ["9.4", "MCE-052", "Limited reader examples", "original download", true],
      ["9.1", "MCE-055", "Dattum policy", "ordinary active element", true],
      ["4", "MCE-011", "Review only", "specification’s examples", false],
      ["2", "MCE-002", "Deferred", "W3C editions", false],
      ["7.6", "MCE-026", "Limited reader examples", "§7.6", true],
    ] as const) {
      await section.selectOption(clause);
      await item.selectOption(key);
      const text = await panel.innerText();
      assert(text.includes(label) && text.includes(note), key);
      assert.equal(text.includes("reader.test.ts -t " + key), linked);
      assert.doesNotMatch(text, /\b(passed|conformant|verified)\b/i);
    }
    await section.selectOption("A.2.7");
    assert.equal(await item.count(), 0);
    assert.match(await panel.innerText(), /Informative/);
    await volume.selectOption("1");
    assert.equal(await section.count(), 0);
    assert.match(await panel.innerText(), /5,039 pages/);
    assert.match(await panel.innerText(), /Clause review pending/);
    await volume.selectOption("3");
    await section.selectOption("8");
    assert.match(await panel.innerText(), /68 declarations/);
    assert.match(await panel.innerText(), /CT_Worksheet/);
    await target.selectOption("strict");
    assert.match(await panel.innerText(), /purl.oclc.org/);
    const desktop = page.viewportSize()!;
    await page.setViewportSize({ width: 375, height: 760 });
    assert.ok(
      await panel.evaluate(
        (n) =>
          n.scrollWidth <= n.clientWidth + 1 &&
          n.getBoundingClientRect().right <= innerWidth + 1,
      ),
    );
    await page.setViewportSize(desktop);
    await target.selectOption("iso");
    await missing().waitFor();
    assert.equal(await result.count(), 0);
    await page
      .getByText("ISO source files are unavailable.", { exact: true })
      .waitFor();
    await target.selectOption("ecma");
    await check().waitFor();
    assert.equal(await declaration.inputValue(), "CT_Cell");
    await page.getByText("Fixture verification", { exact: true }).click();
    const edit = async (text: string) => {
      const field = page.getByLabel("Cell value");
      await field.fill(text);
      await field.press("Enter");
    };
    await edit("Coffee");
    await button("Orders").click();
    const b2 = page.getByRole("gridcell", { name: "5", exact: true });
    await b2.dblclick();
    const local = page.locator("td textarea:focus");
    await local.fill("invalid");
    await local.press("Enter");
    await page.getByRole("alert").waitFor();
    assert.equal(await local.inputValue(), "invalid");
    await local.press("Escape");
    const bar = page.getByLabel("Cell value");
    await b2.dblclick();
    await local.fill("32");
    const viewport = page.locator(".sheet-window");
    await viewport.evaluate((el) => (el.scrollTop = 1900));
    await page.locator("td textarea").waitFor({ state: "detached" });
    await page.keyboard.press("ArrowRight");
    assert.equal(await bar.inputValue(), "32");
    assert(await bar.evaluate((el) => document.activeElement === el));
    await viewport.evaluate((el) => (el.scrollTop = 0));
    await b2.waitFor();
    await bar.fill("invalid");
    await page.locator('td[data-row="2"][data-column="2"]').click();
    assert(await bar.evaluate((el) => document.activeElement === el));
    await page.keyboard.press("ArrowDown");
    assert.equal(await bar.inputValue(), "invalid");
    await bar.press("Escape");
    await b2.click();
    await edit("bad");
    await page.getByRole("alert").waitFor();
    await edit("9");
    await button("Undo").click();
    await b2.waitFor();
    await edit("17");
    const download = async (label: string) => {
      const [download] = await Promise.all([
        page.waitForEvent("download"),
        button(label).click(),
      ]);
      return download.path();
    };
    assert.deepEqual(
      await readFile(await download("Download original")),
      await readFile(fixture),
    );
    await button("Download data-only copy").click();
    await page.getByText(/Styles, drawings/).waitFor();
    const file = await download("Confirm download");
    if (process.env.DATTUM_COPY)
      await import("node:fs/promises").then((fs) =>
        fs.copyFile(file, process.env.DATTUM_COPY!),
      );
    await open(file);
    async function inspect(name: string, address: string, kind: string) {
      await page.getByRole("gridcell", { name, exact: true }).click();
      const inspector = page.locator("aside dl");
      assert.equal(
        await inspector
          .locator("div")
          .filter({ has: page.getByText("address", { exact: true }) })
          .locator("dd")
          .innerText(),
        address,
      );
      assert.equal(
        await inspector
          .locator("div")
          .filter({ has: page.getByText("kind", { exact: true }) })
          .locator("dd")
          .innerText(),
        kind,
      );
    }
    // The source has no saved tab. Wait for the new file before checking
    // the same Orders sheet that was active when the copy was confirmed.
    await page.getByText("Original opens on Orders", { exact: true }).waitFor();
    assert.equal(await button("Orders").getAttribute("aria-pressed"), "true");
    await inspect("17", "B2", "number");
    await inspect("=B2*2", "C2", "formula");
    await button("Stock").click();
    await inspect("Coffee", "A1", "text");
    await button("Orders").click();
    await page.locator("input[type=file]").setInputFiles({
      name: "broken.xlsx",
      mimeType: "application/octet-stream",
      buffer: Buffer.from("broken"),
    });
    await page.getByText(/Could not read this XLSX file/).waitFor();
    await page.getByRole("gridcell", { name: "17", exact: true }).waitFor();
    await open("packages/xlsx/fixtures/typed-calc.xlsx");
    await inspect("Café", "A1", "text");
    await inspect("12", "C2", "number");
    await inspect("24", "D2", "formula");
    await button("Spare").click();
    assert.equal(await page.locator("td[aria-selected]").innerText(), "");
    const jump = async (address: string) => {
      const input = page.getByLabel("Go to cell", { exact: true });
      await input.fill(address);
      await input.press("Enter");
    };
    await jump("XFD1048576");
    const selected = page.locator("td[aria-selected]");
    await selected.waitFor();
    assert.equal(
      await selected.evaluate((n) => document.activeElement === n),
      true,
    );
    assert.ok((await page.locator("tbody td").count()) < 500);
    await edit("  Far   away  ");
    await jump("Z50000");
    await page
      .locator(".sheet-window")
      .evaluate((node) => (node.scrollTop += 3000));
    await selected.waitFor({ state: "detached" });
    await page.keyboard.press("ArrowDown");
    assert.equal(
      await page.locator(".formula-bar strong").innerText(),
      "Z50001",
    );
    await jump("XFD1048576");
    assert.ok(
      await page
        .getByRole("rowheader", { name: "1048576", exact: true })
        .evaluate((el) => el.clientWidth >= el.scrollWidth),
    );
    await jump("A1");
    await jump("XFD1048576");
    assert.equal(await selected.innerText(), "  Far   away  ");
    await page.keyboard.press("ArrowLeft");
    await button("Items").click();
    await button("Spare").click();
    await selected.waitFor();
    assert.equal(
      await page.locator(".formula-bar strong").innerText(),
      "XFC1048576",
    );
    await page.locator(".dattum-viewport").evaluate((n) => {
      n.scrollTop = 0;
      n.scrollLeft = 0;
    });
    await page.getByRole("rowheader", { name: "1", exact: true }).waitFor();
    await jump("XFE1");
    await page.getByRole("alert").waitFor();
    await page.setViewportSize({ width: 390, height: 844 });
    await jump("Z2000");
    await selected.waitFor();
    assert.equal(
      await page.evaluate(() => document.documentElement.scrollWidth),
      390,
    );
    await button("Return to sample").click();
    await button("Open formula sample").click();
    await button("Orders").click();
    const status = page.locator("[data-expression]");
    const select = async (a: string) => {
      await page.getByLabel("Go to cell").fill(a);
      await button("Go").click();
    };
    await select("C2");
    await status.waitFor();
    assert.match(await status.innerText(), /unverified · 10/);
    await page.keyboard.press("Shift+ArrowRight");
    assert.match(await status.innerText(), /unverified · 10/);
    await select("D2");
    assert.match(await status.innerText(), /missing/);
    await select("E2");
    assert.match(await status.innerText(), /unsupported/);
    await select("F2");
    assert.match(await status.innerText(), /Literal text/);
    await select("B2");
    await edit("8");
    await select("C2");
    assert.match(await status.innerText(), /stale · 10/);
    assert(await button("Download data-only copy").isDisabled());
    assert.deepEqual(
      await readFile(await download("Download original")),
      await readFile("packages/xlsx/fixtures/formulas.xlsx"),
    );
    await button("Return to sample").click();
    const strictSource = "packages/xlsx/fixtures/dialect-strict.xlsx";
    await open(strictSource);
    const identity = page.getByRole("group", { name: "Source workbook" });
    await identity.getByText("XLSX Strict", { exact: true }).waitFor();
    assert.match(await identity.innerText(), /Edition unknown/);
    await identity.getByText("4 source parts", { exact: true }).click();
    for (const name of [
      "xl/workbook.xml",
      "xl/styles.xml",
      "xl/sharedStrings.xml",
      "xl/worksheets/sheet1.xml",
    ])
      assert.ok((await identity.innerText()).includes(name));
    await inspect("5", "B1", "number");
    await edit("14");
    await cancelInspection(page);
    await inspectSource(page);
    const broken = unzipSync(await readFile(strictSource));
    const key = "xl/workbook.xml";
    broken[key] = strToU8(
      strFromU8(broken[key]).replace(
        'conformance="strict"',
        'conformance="transitional"',
      ),
    );
    await page.locator("input[type=file]").setInputFiles({
      name: "mixed.xlsx",
      mimeType: "application/octet-stream",
      buffer: Buffer.from(zipSync(broken)),
    });
    await page
      .getByText(/declared XLSX format conflicts.+Strict or Transitional/)
      .waitFor();
    await inspect("14", "B1", "number");
    await button("Undo").click();
    await inspect("5", "B1", "number");
    await button("Redo").click();
    assert.deepEqual(
      await readFile(await download("Download original")),
      await readFile(strictSource),
    );
    await button("Download data-only copy").click();
    await page.getByText(/Converts Strict to Transitional/).waitFor();
    const strictTarget = page.getByRole("radio", {
      name: "Strict",
      exact: true,
    });
    await strictTarget.check();
    await page.getByText(/Creates a Strict file/).waitFor();
    await page.getByText(/Dates appear as serial numbers/).waitFor();
    await page.evaluate(() => {
      const previous = Worker.prototype.postMessage;
      Worker.prototype.postMessage = function () {
        Worker.prototype.postMessage = previous;
      };
    });
    const ownsFocus = (name: string) =>
      button(name).evaluate((el) => el === document.activeElement);
    await button("Confirm download").press("Enter");
    await button("Cancel export").waitFor();
    assert(await ownsFocus("Cancel export"));
    await page.keyboard.press("Enter");
    await page.getByText("Export cancelled", { exact: true }).waitFor();
    assert(await ownsFocus("Confirm download"));
    assert(await strictTarget.isChecked());
    const retained = await download("Confirm download");
    assert(await ownsFocus("Download data-only copy"));
    checkWriterDialect(await readFile(retained), "strict");
    if (process.env.DATTUM_OUTPUT)
      await import("node:fs/promises").then((fs) =>
        fs.copyFile(
          retained,
          join(process.env.DATTUM_OUTPUT!, "strict-retained.xlsx"),
        ),
      );
    assert.deepEqual(
      await readFile(await download("Download original")),
      await readFile(strictSource),
    );
    await open(retained);
    // The source is Strict too. Wait for the new package to replace it.
    await identity.getByText("2 source parts", { exact: true }).waitFor();
    await identity.getByText("XLSX Strict", { exact: true }).waitFor();
    await inspect("14", "B1", "number");
    await inspect("=B1*2", "C1", "formula");
    await button("Download data-only copy").click();
    await page.getByText(/Converts Strict to Transitional/).waitFor();
    const converted = await download("Confirm download");
    checkWriterDialect(await readFile(converted), "transitional");
    if (process.env.DATTUM_OUTPUT)
      await import("node:fs/promises").then((fs) =>
        fs.copyFile(
          converted,
          join(process.env.DATTUM_OUTPUT!, "strict-copy.xlsx"),
        ),
      );
    await open(converted);
    await identity.getByText("XLSX Transitional", { exact: true }).waitFor();
    await inspect("14", "B1", "number");
    await inspect("=B1*2", "C1", "formula");
    await inspect(
      "http://purl.oclc.org/ooxml/spreadsheetml/main",
      "A2",
      "text",
    );
    await inspectCatalog(page);
    await inspectAtScale(page);
    assert.deepEqual(requests, []);
    assert.deepEqual(errors, []);
    console.log(
      "Offline XLSX import, edits, undo, original, data-only copy, reopen and failure recovery passed",
    );
  } finally {
    await browser.close();
  }
} finally {
  await server?.close();
}

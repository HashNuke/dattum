import { readFile, writeFile } from "node:fs/promises";
import { join } from "node:path";
import { mixedMetadata } from "./office-files.js";
import { strFromU8, unzipSync } from "fflate";
import assert from "node:assert/strict";
import type { Browser, Locator } from "playwright";
import { checkWriterDialect } from "../../packages/xlsx/writer-contract.js";
import { fileAction } from "./starter-scenario.js";
import { controls } from "./line-controls.js";

const sheet = "xl/worksheets/sheet1.xml";

function checkCopy(bytes: Buffer, dialect: "strict" | "transitional") {
  checkWriterDialect(bytes, dialect);
  const files = unzipSync(bytes);
  assert.deepEqual(Object.keys(files).sort(), [
    "[Content_Types].xml",
    "_rels/.rels",
    "xl/_rels/workbook.xml.rels",
    "xl/workbook.xml",
    sheet,
  ]);
  assert.match(strFromU8(files["xl/workbook.xml"]), /name="Orders"/);
  const xml = strFromU8(files[sheet]);
  assert.match(xml, /<c r="B1"><v>8<\/v><\/c>/);
  assert.match(xml, /<c r="C1"><f>B1\*2<\/f><\/c>/);
  assert.match(xml, /<c r="E1"><v>0\.125<\/v><\/c>/);
  for (const entry of Object.values(files))
    assert.doesNotMatch(
      strFromU8(entry),
      /dyDescent|revisionPtr|absPath|synthetic|extLst|:uid=|knownFonts|styles\.xml/,
    );
}

/** Confirm data-only loss offline. Check every downloaded byte in both
 * hosts and use the public picker again to inspect the edited workbook. */
export async function exerciseOffice(browser: Browser, base: string) {
  for (const touch of [false, true])
    for (const main of [false, true]) {
      const page = await browser.newPage({
        viewport: { width: touch ? 375 : 1240, height: 800 },
        hasTouch: touch,
      });
      page.setDefaultTimeout(6000);
      const errors: Error[] = [],
        requests: string[] = [];
      const activate = (l: Locator) => (touch ? l.tap() : l.click());
      const button = (name: string) =>
        page.getByRole("button", { name, exact: true });
      const { cell, formula } = controls(page);
      const report = page.getByRole("group", { name: "Source workbook" });
      const review = async () => {
        if (main)
          await activate(page.getByRole("button", { name: /^Review import/ }));
        await report.waitFor();
      };
      const close = async () => {
        if (main)
          await activate(
            page
              .getByRole("dialog", { name: "Import details" })
              .getByRole("button", { name: "Close", exact: true }),
          );
      };
      const open = async (name: string, buffer: Buffer) => {
        const input = { name, buffer, mimeType: "application/octet-stream" };
        if (main) {
          const [picker] = await Promise.all([
            page.waitForEvent("filechooser"),
            fileAction(page, "Open XLSX"),
          ]);
          await picker.setFiles(input);
          await page.getByRole("main", { name, exact: true }).waitFor();
        } else {
          await activate(button("Return to sample"));
          await page.locator("input[type=file]").first().setInputFiles(input);
        }
        await button("Orders").waitFor();
      };
      const download = async (label: string) => {
        const [file] = await Promise.all([
          page.waitForEvent("download"),
          activate(button(label)),
        ]);
        return readFile(await file.path());
      };
      const dialect = main ? "strict" : "transitional";
      const name = "metadata-" + dialect + ".xlsx";
      const input = await readFile("packages/xlsx/fixtures/" + name);
      try {
        page.on("pageerror", (e) => errors.push(e));
        await page.goto(
          new URL(main ? "spreadsheet/" : "demos/workbooks/", base).href,
        );
        if (main) await cell("A1").waitFor();
        else await page.getByText("Ready for offline use").waitFor();
        page.on("request", (r) => {
          if (/^https?:/.test(r.url())) requests.push(r.url());
        });
        await page.context().setOffline(true);
        if (main) await open(name, input);
        else await activate(button("Open metadata sample"));
        await button("Orders").waitFor();
        assert.equal(await cell("B1").innerText(), "5");
        assert.equal(await cell("C1").innerText(), "10");
        if (!touch) assert.equal(await cell("E1").innerText(), "12.50%");
        await cell("B1").dblclick();
        const inline = cell("B1").locator("textarea");
        await inline.fill("8");
        await inline.press("Enter");
        assert.equal(await cell("B1").innerText(), "8");
        assert.equal(await cell("C1").innerText(), "Stale");
        await review();
        await page.getByText(/Data-only copies omit Office metadata/).waitFor();
        await activate(report.getByText("Compatibility details · 3 parts"));
        await report.getByText("Skipped 1 optional group").waitFor();
        assert.equal(
          await report.getByText(/different cell values/).count(),
          0,
        );
        assert.deepEqual(await download("Download original"), input);
        await activate(button("Download data-only copy"));
        await page
          .locator(".copy-loss")
          .getByText(/row heights.*revision IDs and file locations/)
          .waitFor();
        await page
          .locator(".copy-loss")
          .getByText(/Cached results are removed/)
          .waitFor();
        if (main)
          await activate(
            page.getByRole("radio", { name: "Strict", exact: true }),
          );
        assert(
          await report.evaluate((el) => el.scrollWidth <= el.clientWidth + 1),
        );
        assert(
          await page.evaluate(
            () => document.documentElement.scrollWidth <= innerWidth + 1,
          ),
        );
        const bytes = await download("Confirm download");
        checkCopy(bytes, dialect);
        if (!touch && process.env.DATTUM_OUTPUT) {
          await writeFile(
            join(
              process.env.DATTUM_OUTPUT,
              "metadata-copy-" + dialect + ".xlsx",
            ),
            bytes,
          );
        }
        await close();
        await open("copy.xlsx", bytes);
        assert.equal(await cell("A1").innerText(), "Coffee");
        assert.equal(await cell("B1").innerText(), "8");
        await formula("C1", "B1*2");
        if (!touch) assert.equal(await cell("E1").innerText(), "0.125");
        await review();
        assert.equal(
          await report.getByText(/Compatibility details/).count(),
          0,
        );
        await close();
        const mixed = mixedMetadata(input);
        await open("mixed.xlsx", mixed);
        assert.equal(await cell("B1").innerText(), "5");
        await review();
        await page.getByText(/Compatibility markup may affect data/).waitFor();
        await report
          .getByText("Another app may show different cell values.")
          .waitFor();
        assert(await button("Download data-only copy").isDisabled());
        if (main) {
          const message = await page
            .getByRole("dialog", { name: "Import details" })
            .innerText();
          assert.match(message, /The original excludes your edits/);
          assert.match(message, /Only supported changes can be downloaded/);
        }
        assert.deepEqual(await download("Download original"), mixed);
        assert.deepEqual(requests, []);
        assert.deepEqual(errors, []);
      } finally {
        await page.close();
      }
    }
}

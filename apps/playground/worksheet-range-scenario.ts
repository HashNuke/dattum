import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import type { Browser, Locator } from "playwright";
import { checkWriterDialect } from "../../packages/xlsx/writer-contract.js";
import { controls } from "./line-controls.js";
import { fileAction } from "./starter-scenario.js";

function changeCatalog(bytes: Buffer, change: (xml: string) => string) {
  const files = unzipSync(bytes);
  const path = "xl/worksheets/sheet2.xml";
  const before = strFromU8(files[path]);
  const after = change(before);
  assert.notEqual(after, before);
  files[path] = strToU8(after);
  return Buffer.from(zipSync(files, { mtime: new Date(2000, 0, 1) }));
}

/** Compare the exact input with a contrary cell position in both import
 * views. A successful visit must focus a visible cell without adding undo. */
export async function exerciseWorksheetRanges(browser: Browser, base: string) {
  for (const main of [false, true]) {
    const page = await browser.newPage({
      viewport: main
        ? { width: 320, height: 568 }
        : { width: 1240, height: 800 },
      hasTouch: main,
    });
    const { cell, label } = controls(page);
    const errors: Error[] = [],
      requests: string[] = [];
    page.on("pageerror", (error) => errors.push(error));
    page.setDefaultTimeout(7500);
    const button = (name: string) =>
      page.getByRole("button", { name, exact: true });
    const activate = (l: Locator) => (main ? l.tap() : l.press("Enter"));
    const dialog = page.getByRole("dialog", { name: "Import details" });
    const section = page.locator(".source-range");
    const dialect = main ? "strict" : "transitional";
    const file = "dimensions-" + dialect + ".xlsx";
    const original = await readFile("packages/xlsx/fixtures/" + file);
    async function review() {
      if (main)
        await activate(page.getByRole("button", { name: /^Review import/ }));
      await section.waitFor();
    }
    async function open(name: string, bytes: Buffer) {
      const [picker] = await Promise.all([
        page.waitForEvent("filechooser"),
        main ? fileAction(page, "Open XLSX") : activate(button("Open XLSX")),
      ]);
      await picker.setFiles({
        name,
        buffer: bytes,
        mimeType: "application/octet-stream",
      });
      await page
        .getByRole(main ? "main" : "heading", { name, exact: true })
        .waitFor();
      await review();
    }
    async function jump(at: string) {
      await activate(button("Go to " + at));
      if (main) await dialog.waitFor({ state: "detached" });
      const landed = cell(at);
      await landed.waitFor();
      await page.locator("td:focus").waitFor();
      assert(
        await landed.evaluate((el) => {
          const box = el.getBoundingClientRect();
          return (
            document.activeElement === el &&
            el.contains(
              document.elementFromPoint(
                box.x + box.width / 2,
                box.y + box.height / 2,
              ),
            )
          );
        }),
        "Keep selection and keyboard focus together at " + at,
      );
      assert(await button("Undo").isDisabled());
    }
    async function closeReview() {
      if (main)
        await activate(
          dialog.getByRole("button", { name: "Close", exact: true }),
        );
    }
    // A data-only copy drops the blank B3 style. Once F9 is cleared
    // the only remaining record in Catalog is A1.
    async function rebuild(kind: "edit" | "clear") {
      const ref = kind === "edit" ? "A1:F9" : "A1";
      const choice = button("Download data-only copy");
      await activate(choice);
      await page
        .locator(".copy-loss")
        .getByText(/rebuilds saved ranges from exported cells/)
        .waitFor();
      if (kind === "edit") {
        await activate(button("Keep editing"));
        assert.equal(await button("Confirm download").count(), 0);
        await activate(choice);
      }
      if (main)
        await page.getByRole("radio", { name: "Strict", exact: true }).check();
      const [copy] = await Promise.all([
        page.waitForEvent("download"),
        activate(button("Confirm download")),
      ]);
      const data = await readFile(await copy.path());
      checkWriterDialect(data, dialect);
      const parts = unzipSync(data);
      const catalog = strFromU8(parts["xl/worksheets/sheet2.xml"]);
      assert.match(strFromU8(parts["xl/workbook.xml"]), /activeTab="1"/);
      assert.match(
        strFromU8(parts["xl/worksheets/sheet1.xml"]),
        /<dimension ref="A1:E3"\/>/,
      );
      assert(catalog.includes('<dimension ref="' + ref + '"/><sheetViews>'));
      assert.deepEqual(
        [...catalog.matchAll(/<c r="([^"]+)"/g)].map((m) => m[1]),
        kind === "edit" ? ["A1", "F9"] : ["A1"],
      );
      const name = "range-" + kind + "-" + dialect + ".xlsx";
      if (process.env.DATTUM_OUTPUT)
        await copy.saveAs(process.env.DATTUM_OUTPUT + "/" + name);
      await closeReview();
      await open(name, data);
      assert.match(await section.innerText(), /Original range · Catalog/);
      assert.equal(await section.getAttribute("open"), null);
      await activate(section.locator("summary"));
      assert.deepEqual(await section.locator("dd").allTextContents(), [
        ref,
        ref,
      ]);
      assert.equal(await section.getByRole("button").count(), 0);
      await closeReview();
      assert.equal(await cell("A1").innerText(), "Cocoa");
      assert(await button("Undo").isDisabled());
    }
    try {
      await page.goto(
        new URL(main ? "spreadsheet/" : "demos/workbooks/", base).href,
      );
      if (main) await cell("A1").waitFor();
      else await page.getByText("Ready for offline use").waitFor();
      page.on("request", (r) => {
        if (/^https?:/.test(r.url())) requests.push(r.url());
      });
      await page.context().setOffline(true);
      if (main) await open(file, original);
      else {
        await activate(button("Open saved range sample"));
        await review();
      }
      assert.match(await section.innerText(), /Original range · Catalog/);
      assert.deepEqual(await section.locator("dd").allTextContents(), [
        "A1",
        "A1:F9",
      ]);
      assert.match(
        await section.innerText(),
        /F9 contains data outside the saved range/,
      );
      if (main)
        assert(await dialog.evaluate((el) => el.scrollWidth <= el.clientWidth));
      await jump("F9");
      assert.equal(await cell("F9").innerText(), "Water");
      await activate(button("Orders"));
      await review();
      assert.match(await section.innerText(), /Original range · Orders/);
      assert.equal(await section.getAttribute("open"), null);
      await activate(section.locator("summary"));
      assert.deepEqual(await section.locator("dd").allTextContents(), [
        "A1:E3",
        "A1:E3",
      ]);
      assert.equal(await button("Go to F9").count(), 0);
      await closeReview();
      await activate(button("Catalog"));
      await cell("F9").dblclick();
      await cell("F9").locator("textarea").fill("Juice");
      await page.keyboard.press("Enter");
      assert.equal(await cell("F9").innerText(), "Juice");
      await review();
      assert.deepEqual(await section.locator("dd").allTextContents(), [
        "A1",
        "A1:F9",
      ]);
      assert.equal(await button("Go to F9").count(), 0);
      const [download] = await Promise.all([
        page.waitForEvent("download"),
        activate(button("Download original")),
      ]);
      assert.deepEqual(await readFile(await download.path()), original);
      await rebuild("edit");
      const address = main
        ? label
        : page.getByLabel("Go to cell", { exact: true });
      await address.fill("F9");
      await address.press("Enter");
      assert.equal(await cell("F9").innerText(), "Juice");
      await cell("F9").dblclick();
      await cell("F9").locator("textarea").fill("");
      await page.keyboard.press("Enter");
      assert.equal(await cell("F9").innerText(), "");
      await review();
      await rebuild("clear");
      await open(
        "wide.xlsx",
        changeCatalog(original, (x) =>
          x.replace('dimension ref="A1"', 'dimension ref="A1:XFD1048576"'),
        ),
      );
      await activate(section.locator("summary"));
      assert.match(await section.innerText(), /Formatting can extend/);
      assert.deepEqual(await section.locator("dd").allTextContents(), [
        "A1:XFD1048576",
        "A1:F9",
      ]);
      assert.equal(await section.getByRole("button").count(), 0);
      await closeReview();
      await open(
        "unreadable.xlsx",
        changeCatalog(original, (x) =>
          x.replace('dimension ref="A1"', 'dimension ref="PrivateTag!A1"'),
        ),
      );
      assert.deepEqual(await section.locator("dd").allTextContents(), [
        "Invalid",
        "A1:F9",
      ]);
      assert.doesNotMatch(
        await page.locator("body").ariaSnapshot(),
        /PrivateTag/,
      );
      assert.equal(await section.getByRole("button").count(), 0);
      await closeReview();
      await open(
        "blank.xlsx",
        changeCatalog(original, (x) =>
          x.replace('<c r="F9" t="s"><v>3</v></c>', ""),
        ),
      );
      assert.match(await section.innerText(), /B3 is a blank cell outside/);
      await jump("B3");
      const hidden = unzipSync(
        await readFile("packages/xlsx/fixtures/hidden-strict.xlsx"),
      );
      for (const [number, ref] of [
        [1, "U777"],
        [3, "V888"],
      ] as const) {
        const path = "xl/worksheets/sheet" + number + ".xml";
        hidden[path] = strToU8(
          strFromU8(hidden[path]).replace(
            "<sheetData>",
            '<dimension ref="' + ref + '"/><sheetData>',
          ),
        );
      }
      const privateInfo = /U777|V888/;
      const assertPrivate = async () => {
        assert.doesNotMatch(
          await page.locator("body").ariaSnapshot(),
          privateInfo,
        );
        assert.doesNotMatch(
          (await page.locator("body").textContent()) ?? "",
          privateInfo,
        );
        assert.doesNotMatch(
          (
            await page
              .locator('[role="alert"],[role="status"],[aria-live]')
              .allTextContents()
          ).join(" "),
          privateInfo,
        );
      };
      await open(
        "tabs.xlsx",
        Buffer.from(zipSync(hidden, { mtime: new Date(2000, 0, 1) })),
      );
      await assertPrivate();
      await activate(button("Hidden sheets"));
      const search = page.getByRole("combobox", {
        name: "Search hidden sheets",
      });
      await search.fill("Rates");
      await search.press("Enter");
      await page
        .getByText("1 hidden in this session.", { exact: false })
        .waitFor();
      await assertPrivate();
      await closeReview();
      await activate(button("Rates"));
      await review();
      assert.deepEqual(await section.locator("dd").allTextContents(), [
        "U777",
        "A1:C2",
      ]);
      assert.doesNotMatch(
        await page.locator("body").ariaSnapshot(),
        /V888|Internal/,
      );
      await closeReview();
      await activate(button("Undo"));
      await review();
      await assertPrivate();
      assert.equal(await button("Rates").count(), 0);
      assert.deepEqual(errors, []);
      assert.deepEqual(requests, []);
    } finally {
      await page.close();
    }
  }
}

import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import type { Browser, Locator } from "playwright";
import { controls } from "./line-controls.js";
import { fileAction } from "./starter-scenario.js";
import { checkRangeCopy, staleRange } from "./range-copy-control.js";

/** Keep an exact saved range across a shared label edit and reject a stale
 * counterpart. The original must remain available after either outcome. */
export async function exercisePreservedRanges(browser: Browser, base: string) {
  for (const main of [false, true]) {
    const page = await browser.newPage({
      viewport: main
        ? { width: 320, height: 568 }
        : { width: 1240, height: 800 },
      hasTouch: main,
    });
    page.setDefaultTimeout(7500);
    const dialect = main ? "strict" : "transitional";
    const name = "exact-ranges-" + dialect + ".xlsx";
    const source = await readFile("packages/xlsx/fixtures/" + name);
    const { cell, label } = controls(page);
    const button = (name: string) =>
      page.getByRole("button", { name, exact: true });
    const activate = (l: Locator) => (main ? l.tap() : l.press("Enter"));
    const dialog = page.getByRole("dialog", { name: "Import details" });
    const group = page.getByRole("group", { name: "Edited copy", exact: true });
    const status = group.getByRole("status");
    const save = button("Download edited copy");
    const errors: Error[] = [],
      requests: string[] = [],
      downloads: string[] = [];
    async function open(name: string, buffer: Buffer) {
      const [picker] = await Promise.all([
        page.waitForEvent("filechooser"),
        main ? fileAction(page, "Open XLSX") : activate(button("Open XLSX")),
      ]);
      await picker.setFiles({
        name,
        buffer,
        mimeType: "application/octet-stream",
      });
      await page
        .getByRole(main ? "main" : "heading", { name, exact: true })
        .waitFor();
      const address = main
        ? label
        : page.getByLabel("Go to cell", { exact: true });
      await address.fill("F9");
      await address.press("Enter");
      await cell("F9").waitFor();
    }
    async function edit() {
      const target = cell("F9");
      assert.equal(await target.innerText(), "Water");
      await target.dblclick();
      const field = target.locator("textarea");
      await field.fill("Cocoa");
      await field.press("Enter");
      assert.equal(await target.innerText(), "Cocoa");
    }
    async function check() {
      if (main)
        await activate(page.getByRole("button", { name: /^Review import/ }));
      await activate(button("Check edited copy"));
    }
    async function close() {
      if (!main) return;
      await activate(
        dialog.getByRole("button", { name: "Close", exact: true }),
      );
      await dialog.waitFor({ state: "detached" });
    }
    async function original(expected: Buffer) {
      const [download] = await Promise.all([
        page.waitForEvent("download"),
        activate(button("Download original")),
      ]);
      assert.deepEqual(await readFile(await download.path()), expected);
    }
    try {
      page.on("pageerror", (error) => errors.push(error));
      page.on("download", (f) => downloads.push(f.suggestedFilename()));
      await page.goto(
        new URL(main ? "spreadsheet/" : "demos/workbooks/", base).href,
      );
      if (main) await cell("A1").waitFor();
      else await page.getByText("Ready for offline use").waitFor();
      page.on("request", (r) => {
        if (/^https?:/.test(r.url())) requests.push(r.url());
      });
      await page.context().setOffline(true);
      await open(name, source);
      await edit();
      await check();
      await save.waitFor();
      const detail = await status.innerText();
      assert.match(detail, /2 saved worksheet ranges kept/);
      assert.match(detail, /3 saved formula results removed/);
      assert.match(detail, /Shared labels decreased from 4 to 3/);
      if (main)
        assert(await dialog.evaluate((el) => el.scrollWidth <= el.clientWidth));
      await activate(button("Close review"));
      assert.equal(await save.count(), 0);
      assert.doesNotMatch(await status.innerText(), /worksheet range/);
      await activate(button("Check edited copy"));
      await save.waitFor();
      assert.deepEqual(downloads, []);
      const [download] = await Promise.all([
        page.waitForEvent("download"),
        activate(save),
      ]);
      const data = await readFile(await download.path());
      checkRangeCopy(source, data, "merge");
      const file = "kept-merge-" + dialect + ".xlsx";
      if (process.env.DATTUM_OUTPUT)
        await download.saveAs(process.env.DATTUM_OUTPUT + "/" + file);
      await original(source);
      await close();
      await open(file, data);
      assert.equal(await cell("F9").innerText(), "Cocoa");
      assert(await button("Undo").isDisabled());
      const stale = staleRange(source);
      await open("stale.xlsx", stale);
      await edit();
      await check();
      await status
        .getByText(/can’t preserve all features on these sheets/)
        .waitFor();
      assert.equal(await save.count(), 0);
      assert.doesNotMatch(await status.innerText(), /worksheet range/);
      await original(stale);
      await close();
      await activate(button("Undo"));
      assert.equal(await cell("F9").innerText(), "Water");
      await check();
      await status.getByText(/No changes to save/).waitFor();
      assert.equal(await save.count(), 0);
      assert.doesNotMatch(await status.innerText(), /worksheet range/);
      await original(stale);
      await close();
      assert.equal(downloads.length, 4);
      assert.deepEqual(errors, []);
      assert.deepEqual(requests, []);
    } finally {
      await page.close();
    }
  }
}

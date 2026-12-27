import assert from "node:assert/strict";
import { readFile, writeFile } from "node:fs/promises";
import { join } from "node:path";
import type { Browser, Locator } from "playwright";
import { controls } from "./line-controls.js";
import { fileAction } from "./starter-scenario.js";
import { checkArchive } from "./preserve-scenario.js";

/** Python extends just the worksheet. Apache also extends the directory.
 * Both sources are independently packaged copies of the Orders fixtures. */
export async function exerciseZip64(browser: Browser, base: string) {
  for (const main of [true, false]) {
    const page = await browser.newPage({
      viewport: { width: main ? 375 : 1240, height: 800 },
      hasTouch: main,
    });
    page.setDefaultTimeout(6000);
    const dialect = main ? "strict" : "transitional";
    const inputName = main ? "python-stream.xlsx" : "Always-stream.xlsx";
    const expected = main
      ? "ZIP64 (1 entry)"
      : "ZIP64 (directory and 7 entries)";
    const { cell } = controls(page);
    const button = (name: string) =>
      page.getByRole("button", { name, exact: true });
    const activate = (locator: Locator) =>
      main ? locator.tap() : locator.click();
    const importDialog = page.getByRole("dialog", { name: "Import details" });
    const close = async () => {
      if (!main) return;
      await activate(
        importDialog.getByRole("button", { name: "Close", exact: true }),
      );
      await importDialog.waitFor({ state: "detached" });
    };
    const open = async (name: string, buffer: Buffer) => {
      const [picker] = await Promise.all([
        page.waitForEvent("filechooser"),
        main ? fileAction(page, "Open XLSX") : activate(button("Open XLSX")),
      ]);
      await picker.setFiles({
        name,
        buffer,
        mimeType: "application/octet-stream",
      });
    };
    const inspect = async (storage: string) => {
      if (main)
        await activate(page.getByRole("button", { name: /^Review import/ }));
      await activate(button("Inspect file"));
      const dialog = page.getByRole("dialog", { name: "File contents" });
      await dialog.getByText(storage, { exact: true }).waitFor();
      assert(await dialog.evaluate((el) => el.scrollWidth <= el.clientWidth));
      await activate(button("Close file contents"));
      await dialog.waitFor({ state: "detached" });
    };
    const download = async (label: string) => {
      const [file] = await Promise.all([
        page.waitForEvent("download"),
        activate(button(label)),
      ]);
      return readFile(await file.path());
    };
    const requests: string[] = [],
      errors: Error[] = [];
    try {
      const input = await readFile("packages/xlsx/fixtures/zip64/" + inputName);
      const source = await readFile(
        "packages/xlsx/fixtures/dialect-" + dialect + ".xlsx",
      );
      page.on("pageerror", (error) => errors.push(error));
      await page.goto(
        new URL(main ? "spreadsheet/" : "demos/workbooks/", base).href,
      );
      if (main) {
        await cell("A1").waitFor();
        assert.equal(await cell("A1").innerText(), "Region");
      } else await page.getByText("Ready for offline use").waitFor();
      page.on("request", (r) => {
        if (/^https?:/.test(r.url())) requests.push(r.url());
      });
      await page.context().setOffline(true);
      if (main) {
        await fileAction(page, "New blank workbook");
        await page.getByRole("main", { name: /^Book \d+$/ }).waitFor();
        assert.equal((await cell("A1").innerText()).trim(), "");
        await open(inputName, input);
      } else await activate(button("Open ZIP64 sample"));
      await button("Orders").waitFor();
      if (!main)
        assert.equal(await page.locator("h1").innerText(), "Orders-ZIP64.xlsx");
      assert.equal(await cell("C1").innerText(), "10");
      await inspect(expected);
      await close();
      await cell("B1").dblclick();
      const edit = cell("B1").locator("textarea");
      await edit.fill("8");
      await edit.press("Enter");
      assert.equal(await cell("C1").innerText(), "Stale");
      await activate(button("Undo"));
      assert.equal(await cell("B1").innerText(), "5");
      await activate(button("Redo"));
      await open("interrupted.xlsx", input.subarray(0, input.length - 10));
      await page.getByText(/Could not read this XLSX file/).waitFor();
      if (main) await activate(button("Dismiss"));
      assert.equal(await cell("B1").innerText(), "8");
      await inspect(expected);
      assert.deepEqual(await download("Download original"), input);
      await activate(button("Check edited copy"));
      await page
        .getByRole("group", { name: "Edited copy" })
        .getByText(/Repacked as ZIP32/)
        .waitFor();
      const output = await download("Download edited copy");
      checkArchive(source, output, false);
      const name = "zip64-" + dialect + ".xlsx";
      if (process.env.DATTUM_OUTPUT)
        await writeFile(join(process.env.DATTUM_OUTPUT, name), output);
      await close();
      await open(name, output);
      if (main) await page.getByRole("main", { name, exact: true }).waitFor();
      else await page.getByText(name, { exact: true }).first().waitFor();
      await inspect("ZIP32");
      assert.deepEqual(await download("Download original"), output);
      await close();
      assert.equal(await cell("B1").innerText(), "8");
      assert.equal(await cell("E1").innerText(), "12.50%");
      assert.deepEqual(errors, []);
      assert.deepEqual(requests, []);
    } finally {
      await page.close();
    }
  }
}

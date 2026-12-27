import assert from "node:assert/strict";
import { readFile, writeFile } from "node:fs/promises";
import { join } from "node:path";
import { strFromU8, strToU8, unzipSync } from "fflate";
import type { Browser, Locator } from "playwright";
import { controls } from "./line-controls.js";
import { fileAction } from "./starter-scenario.js";

/** Independently specify the byte edits on both source dialects. Replacing
 * Tea with Coffee also moves the Catalog's Water entry into Tea's slot. */
function checkLabels(input: Buffer, output: Buffer, split: boolean) {
  const expected = unzipSync(new Uint8Array(input));
  const rewrite = (path: string, update: (xml: string) => string) => {
    expected[path] = strToU8(update(strFromU8(expected[path])));
  };
  rewrite("xl/workbook.xml", (xml) =>
    xml.replace("</sheets>", '</sheets><calcPr fullCalcOnLoad="1"/>'),
  );
  const withoutCaches = (xml: string) =>
    xml.replace(/<\/f><v>\d+<\/v>/g, "</f>");
  rewrite("xl/worksheets/sheet1.xml", (xml) =>
    split
      ? withoutCaches(xml).replace('r="A1" t="s"><v>0', 'r="A1" t="s"><v>4')
      : withoutCaches(xml).replace('r="A3" t="s"><v>1', 'r="A3" t="s"><v>0'),
  );
  rewrite("xl/worksheets/sheet2.xml", (xml) =>
    split
      ? withoutCaches(xml)
      : withoutCaches(xml).replace('r="A2" t="s"><v>3', 'r="A2" t="s"><v>1'),
  );
  const water = "<si><t>W&#97;ter</t></si>";
  rewrite("xl/sharedStrings.xml", (xml) =>
    split
      ? xml
          .replace('uniqueCount="4"', 'uniqueCount="5"')
          .replace("</sst>", "<si><t>Mocha</t></si></sst>")
      : xml
          .replace('uniqueCount="4"', 'uniqueCount="3"')
          .replace(water, "")
          .replace("<si><t>Tea</t></si>", water),
  );
  const actual = unzipSync(new Uint8Array(output));
  assert.deepEqual(Object.keys(actual).sort(), Object.keys(expected).sort());
  for (const [path, bytes] of Object.entries(expected))
    assert.deepEqual(actual[path], bytes, path);
}

/** Run the same shared-label edit in an offline workbook demo and in an
 * imported spreadsheet. Verify the correction can return from another sheet. */
export async function exerciseShared(browser: Browser, base: string) {
  for (const main of [false, true]) {
    const page = await browser.newPage({
      viewport: { width: main ? 375 : 1240, height: 800 },
      hasTouch: main,
    });
    page.setDefaultTimeout(6000);
    const { cell, label } = controls(page);
    const dialect = main ? "strict" : "transitional";
    const name = "labels-" + dialect + ".xlsx";
    const source = await readFile("packages/xlsx/fixtures/" + name);
    const button = (name: string) =>
      page.getByRole("button", { name, exact: true });
    const activate = (l: Locator) => (main ? l.tap() : l.click());
    const dialog = page.getByRole("dialog", { name: "Import details" });
    const status = page
      .getByRole("group", { name: "Edited copy" })
      .getByRole("status");
    const save = button("Download edited copy");
    const edit = async (at: string, text: string) => {
      const target = cell(at);
      await target.dblclick();
      const input = target.locator("textarea");
      await input.fill(text);
      await input.press("Enter");
    };
    const catalog = async () => {
      if (main) {
        await activate(label);
        await label.fill("Catalog!A3");
        await label.press("Enter");
        assert.equal(await label.inputValue(), "A3");
      } else await activate(button("Catalog"));
      assert.equal(await cell("A1").innerText(), "Cocoa");
      assert.equal(await cell("A2").innerText(), "Water");
      assert.equal(await cell("A3").innerText(), "Coffee");
    };
    const check = async () => {
      if (main)
        await activate(page.getByRole("button", { name: /^Review import/ }));
      await activate(button("Check edited copy"));
    };
    const close = async () => {
      if (!main) return;
      await activate(
        dialog.getByRole("button", { name: "Close", exact: true }),
      );
      await dialog.waitFor({ state: "detached" });
    };
    const download = async (target: Locator) => {
      const [file] = await Promise.all([
        page.waitForEvent("download"),
        activate(target),
      ]);
      return readFile(await file.path());
    };
    const errors: Error[] = [],
      requests: string[] = [],
      downloads: string[] = [];
    try {
      page.on("pageerror", (error) => errors.push(error));
      page.on("download", (file) => downloads.push(file.suggestedFilename()));
      await page.goto(
        new URL(main ? "spreadsheet/" : "demos/workbooks/", base).href,
      );
      if (main) await cell("A1").waitFor();
      else await page.getByText("Ready for offline use").waitFor();
      page.on("request", (r) => {
        if (/^https?:/.test(r.url())) requests.push(r.url());
      });
      await page.context().setOffline(true);
      if (main) {
        const [picker] = await Promise.all([
          page.waitForEvent("filechooser"),
          fileAction(page, "Open XLSX"),
        ]);
        await picker.setFiles({
          name,
          buffer: source,
          mimeType: "application/octet-stream",
        });
        await page.getByRole("main", { name, exact: true }).waitFor();
      } else {
        await activate(button("Open product sample"));
        await page
          .locator(".file-bar")
          .getByText(/Change A1 to Mocha.*Check edited copy/)
          .waitFor();
      }
      await button("Orders").waitFor();
      assert.equal(await cell("A1").innerText(), "Coffee");
      assert.equal(await cell("A2").innerText(), "Coffee");
      await edit("A1", " Mocha");
      await catalog();
      await check();
      await status
        .getByText(/Sheet 1, A1 starts or ends with whitespace/)
        .waitFor();
      assert.equal(await save.count(), 0);
      await activate(button("Go to Sheet 1, A1"));
      await dialog.waitFor({ state: "detached" });
      assert(
        await cell("A1").evaluate((el) => {
          const { left, top, width, height } = el.getBoundingClientRect();
          return (
            el === document.activeElement &&
            el.contains(
              document.elementFromPoint(left + width / 2, top + height / 2),
            )
          );
        }),
        "Focus returns to the affected cell in Orders",
      );
      assert.deepEqual(downloads, []);
      await activate(button("Undo"));
      for (const split of [true, false]) {
        const at = split ? "A1" : "A3";
        const text = split ? "Mocha" : "Coffee";
        await edit(at, text);
        await activate(button("Undo"));
        assert.equal(await cell(at).innerText(), split ? "Coffee" : "Tea");
        await activate(button("Redo"));
        assert.equal(await cell(at).innerText(), text);
        assert.equal(await cell("A2").innerText(), "Coffee");
        await catalog();
        await check();
        await save.waitFor();
        const detail = await status.innerText();
        assert.match(detail, /1 cell changed on 1 sheet/);
        assert.match(
          detail,
          split
            ? /from 4 to 5. Updated 1 label reference/
            : /from 4 to 3. Updated 2 label references/,
        );
        assert.match(detail, /4 parts updated. 4 kept byte for byte/);
        assert.match(detail, /5 saved formula results removed/);
        assert(
          await status.evaluate(
            (el) =>
              el.scrollWidth <= el.clientWidth + 1 &&
              document.documentElement.scrollWidth <= innerWidth + 1,
          ),
        );
        assert.deepEqual(await download(button("Download original")), source);
        const output = await download(save);
        checkLabels(source, output, split);
        const file =
          "labels-" + (split ? "split-" : "merge-") + dialect + ".xlsx";
        if (process.env.DATTUM_OUTPUT)
          await writeFile(join(process.env.DATTUM_OUTPUT, file), output);
        await close();
        await activate(button("Orders"));
        await activate(button("Undo"));
        assert.equal(await cell(at).innerText(), split ? "Coffee" : "Tea");
      }
      assert.equal(downloads.length, 4);
      assert.deepEqual(errors, []);
      assert.deepEqual(requests, []);
    } finally {
      await page.close();
    }
  }
}

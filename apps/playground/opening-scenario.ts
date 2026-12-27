import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import { strToU8, strFromU8, zipSync, unzipSync } from "fflate";
import type { Browser, Locator } from "playwright";
import { checkWriterDialect } from "../../packages/xlsx/writer-contract.js";
import { controls } from "./line-controls.js";
import { fileAction } from "./starter-scenario.js";

/** A saved active position of one designates Catalog, even though its ID is
 * 19 and it has the first worksheet relationship. Test the public navigation
 * paths in the focused example and an imported spreadsheet. */
export async function exerciseOpening(browser: Browser, base: string) {
  for (const main of [false, true]) {
    const page = await browser.newPage({
      viewport: { width: 375, height: 800 },
      hasTouch: true,
    });
    const { cell, label } = controls(page);
    const button = (name: string) =>
      page.getByRole("button", { name, exact: true });
    const selected = (name: string) =>
      page.getByRole("button", { name, pressed: true, exact: true });
    const dialog = page.getByRole("dialog", { name: "Import details" });
    const errors: Error[] = [],
      requests: string[] = [];
    const activate = (l: Locator) => (main ? l.tap() : l.click());
    async function review() {
      if (main)
        await activate(page.getByRole("button", { name: /^Review import/ }));
      await page
        .getByText("Original opens on", { exact: false })
        .first()
        .waitFor();
    }
    const open = async (filename: string, input?: Buffer) => {
      const [picker] = await Promise.all([
        page.waitForEvent("filechooser"),
        main ? fileAction(page, "Open XLSX") : activate(button("Open XLSX")),
      ]);
      const buffer =
        input ?? (await readFile("packages/xlsx/fixtures/" + filename));
      await picker.setFiles({
        name: filename,
        buffer,
        mimeType: "application/octet-stream",
      });
      if (main)
        await page.getByRole("main", { name: filename, exact: true }).waitFor();
      else
        await page
          .getByRole("heading", { name: filename, exact: true })
          .waitFor();
    };
    try {
      page.setDefaultTimeout(6000);
      page.on("pageerror", (error) => errors.push(error));
      await page.goto(
        new URL(main ? "spreadsheet/" : "demos/workbooks/", base).href,
      );
      if (main) await cell("A1").waitFor();
      else {
        await page.getByText("Ready for offline use").waitFor();
        const samples = page.getByRole("group", { name: "Sample workbooks" });
        await samples.waitFor();
        const box = await samples.boundingBox();
        assert(
          box && box.width <= 375 && box.height < 200,
          "Keep the sample controls compact on a phone",
        );
        for (const width of [640, 1180, 1240]) {
          await page.setViewportSize({ width, height: 800 });
          const tops = await samples
            .getByRole("button")
            .evaluateAll((buttons) =>
              buttons.map((b) => b.getBoundingClientRect().top),
            );
          assert.equal(
            new Set(tops).size,
            width === 640 ? 2 : 1,
            "Keep the sample buttons together at " + width + "px",
          );
        }
      }
      page.on("request", (r) => {
        if (/^https?:/.test(r.url())) requests.push(r.url());
      });
      await page.context().setOffline(true);
      if (main) await open("opening-strict.xlsx");
      else await activate(button("Open saved tab sample"));
      await selected("Catalog").waitFor();
      assert.equal(await cell("A1").innerText(), "Cocoa");
      assert(await button("Undo").isDisabled());
      if (main) {
        await label.fill("Catalog!A3");
        await label.press("Enter");
        assert.equal(await label.inputValue(), "A3");
      } else await cell("A3").click();
      await activate(button("Orders"));
      assert.equal(await cell("A1").innerText(), "Coffee");
      await review();
      if (main) await button("Go to Catalog").tap();
      else await button("Go to Catalog").press("Enter");
      await dialog.waitFor({ state: "detached" });
      await selected("Catalog").waitFor();
      assert(
        await cell("A3").evaluate((el) => {
          const { left, top, width, height } = el.getBoundingClientRect();
          return (
            el === document.activeElement &&
            el.contains(
              document.elementFromPoint(left + width / 2, top + height / 2),
            )
          );
        }),
        "Return navigation restores the selected cell and keyboard focus",
      );
      assert(await button("Undo").isDisabled());
      if (main) assert.equal(await label.inputValue(), "A3");
      await activate(button("Orders"));
      await cell("B1").dblclick();
      const input = cell("B1").locator("textarea");
      await input.fill("8");
      await input.press("Enter");
      assert.equal(await cell("C1").innerText(), "Stale");
      await activate(button("Undo"));
      assert.equal(await cell("B1").innerText(), "5");
      await activate(button("Redo"));
      assert.equal(await cell("B1").innerText(), "8");
      await review();
      await activate(button("Download data-only copy"));
      await page
        .locator(".copy-loss")
        .getByText(/The copy opens on Orders/)
        .waitFor();
      const dialect = main ? "strict" : "transitional";
      if (main)
        await page.getByRole("radio", { name: "Strict", exact: true }).check();
      const [copy] = await Promise.all([
        page.waitForEvent("download"),
        activate(button("Confirm download")),
      ]);
      const data = await readFile(await copy.path());
      checkWriterDialect(data, dialect);
      const content = unzipSync(data);
      assert.match(strFromU8(content["xl/workbook.xml"]), /activeTab="0"/);
      assert.match(
        strFromU8(content["xl/worksheets/sheet1.xml"]),
        /tabSelected="1"/,
      );
      assert.doesNotMatch(
        strFromU8(content["xl/worksheets/sheet2.xml"]),
        /tabSelected/,
      );
      if (process.env.DATTUM_OUTPUT)
        await copy.saveAs(
          process.env.DATTUM_OUTPUT + "/opening-data-" + dialect + ".xlsx",
        );
      await activate(button("Check edited copy"));
      const notice = page
        .getByRole("group", { name: "Edited copy" })
        .getByRole("status");
      await notice.getByText(/The edited copy opens on Catalog/).waitFor();
      assert.match(await notice.innerText(), /5 saved formula results removed/);
      const [edited] = await Promise.all([
        page.waitForEvent("download"),
        activate(button("Download edited copy")),
      ]);
      const kept = unzipSync(await readFile(await edited.path()));
      assert.match(
        strFromU8(kept["xl/workbook.xml"]),
        /firstSheet="0" activeTab="1"/,
      );
      assert.doesNotMatch(
        strFromU8(kept["xl/worksheets/sheet1.xml"]),
        /tabSelected/,
      );
      assert.match(
        strFromU8(kept["xl/worksheets/sheet2.xml"]),
        /tabSelected="1"/,
      );
      if (process.env.DATTUM_OUTPUT)
        await edited.saveAs(
          process.env.DATTUM_OUTPUT + "/opening-reviewed-" + dialect + ".xlsx",
        );
      const [original] = await Promise.all([
        page.waitForEvent("download"),
        activate(button("Download original")),
      ]);
      assert.deepEqual(
        await readFile(await original.path()),
        await readFile("packages/xlsx/fixtures/opening-" + dialect + ".xlsx"),
      );
      if (main) {
        await page.keyboard.press("Escape");
        await dialog.waitFor({ state: "detached" });
      }
      await open("opening-calc.xlsx");
      await selected("Catalog").waitFor();
      assert.equal(await cell("A1").innerText(), "Cocoa");
      assert(await button("Undo").isDisabled());
      const source = await readFile(
        "packages/xlsx/fixtures/opening-strict.xlsx",
      );
      const parts = unzipSync(source);
      const book = "xl/workbook.xml";
      parts[book] = strToU8(
        strFromU8(parts[book]).replace('activeTab="1"', 'activeTab="127"'),
      );
      await open(
        "Missing-tab.xlsx",
        Buffer.from(zipSync(parts, { mtime: new Date(2000, 0, 1) })),
      );
      await selected("Orders").waitFor();
      assert.equal(await cell("A1").innerText(), "Coffee");
      if (main)
        await activate(page.getByRole("button", { name: /^Review import/ }));
      await page
        .getByText(
          "The saved opening tab is invalid. The first sheet opens instead.",
          { exact: true },
        )
        .waitFor();
      assert.equal(await button("Go to Catalog").count(), 0);
      assert.deepEqual(errors, []);
      assert.deepEqual(requests, []);
    } finally {
      await page.close();
    }
  }
}

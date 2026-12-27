import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import { strToU8, strFromU8, zipSync, unzipSync } from "fflate";
import type { Browser, Locator } from "playwright";
import { controls } from "./line-controls.js";
import { fileAction } from "./starter-scenario.js";

/** Exercise the visible worksheet projection and deliberately download only
 * the complete original. A visible formula may still name a hidden sheet. */
export async function exerciseHidden(browser: Browser, base: string) {
  for (const main of [false, true]) {
    for (const width of [320, 1240]) {
      const touch = width < 500;
      const page = await browser.newPage({
        viewport: { width, height: touch ? 640 : 800 },
        hasTouch: touch,
      });
      const errors: Error[] = [],
        requests: string[] = [],
        downloads: string[] = [];
      const { cell, label } = controls(page);
      const button = (name: string) =>
        page.getByRole("button", { name, exact: true });
      const activate = (l: Locator) => (touch ? l.tap() : l.click());
      const address = main
        ? label
        : page.getByLabel("Go to cell", { exact: true });
      const strip = page.getByRole("navigation", { name: "Worksheets" });
      const selected = (name: string) =>
        strip.getByRole("button", { name, exact: true, pressed: true });
      const details = page.getByRole("dialog", { name: "Import details" });
      const review = async () => {
        if (main)
          await activate(page.getByRole("button", { name: /^Review import/ }));
        await page.getByRole("group", { name: "Source workbook" }).waitFor();
      };
      const open = async (name: string, buffer: Buffer) => {
        const [chooser] = await Promise.all([
          page.waitForEvent("filechooser"),
          main ? fileAction(page, "Open XLSX") : activate(button("Open XLSX")),
        ]);
        await chooser.setFiles({
          name,
          buffer,
          mimeType: "application/octet-stream",
        });
        await page
          .getByRole(main ? "main" : "heading", { name, exact: true })
          .waitFor();
      };
      const jump = async (value: string) => {
        await address.fill(value);
        await address.press("Enter");
      };
      const dialect = main ? "strict" : "transitional";
      const name = "hidden-links-" + dialect + ".xlsx";
      const source = await readFile("packages/xlsx/fixtures/" + name);
      try {
        page.setDefaultTimeout(6000);
        page.on("pageerror", (error) => errors.push(error));
        page.on("download", (file) => downloads.push(file.suggestedFilename()));
        await page.goto(
          new URL(main ? "spreadsheet/" : "demos/workbooks/", base).href,
        );
        if (main) await cell("A1").waitFor();
        else {
          await page.getByText("Ready for offline use").waitFor();
          const samples = page.getByRole("group", { name: "Sample workbooks" });
          assert(
            await samples
              .getByRole("button")
              .evaluateAll((nodes) =>
                nodes.every(
                  (node) => node.getBoundingClientRect().height >= 44,
                ),
              ),
          );
          assert.equal(
            await samples.evaluate((el) => el.scrollWidth <= el.clientWidth),
            true,
          );
        }
        page.on("request", (r) => {
          if (/^https?:/.test(r.url())) requests.push(r.url());
        });
        await page.context().setOffline(true);
        if (main) await open(name, source);
        else await activate(button("Open hidden sheets sample"));
        await selected("Catalog").waitFor();
        if (!main) {
          assert.equal(
            (await button("Undo").boundingBox())!.y,
            (await button("Redo").boundingBox())!.y,
            "Keep both history buttons on the same line",
          );
        }
        assert.equal(await cell("A1").innerText(), "Cocoa");
        assert.equal(await cell("C2").innerText(), "21");
        assert(await button("Undo").isDisabled());
        assert.doesNotMatch(await strip.ariaSnapshot(), /Rates|Internal/);
        {
          await activate(button("All sheets"));
          const picker = page.getByRole("dialog", { name: "All sheets" });
          const search = picker.getByRole("combobox", {
            name: "Search sheets",
          });
          assert.doesNotMatch(await picker.ariaSnapshot(), /Rates|Internal/);
          assert.match(await picker.ariaSnapshot(), /Orders/);
          await search.fill("Rates");
          await picker.getByText("No matching sheets").waitFor();
          await search.press("Escape");
          await picker.waitFor({ state: "detached" });
        }
        if (touch && !main) {
          await page.setViewportSize({ width: 568, height: 320 });
          const focusedCell = async (pos: string) => {
            const item = cell(pos);
            await item.waitFor();
            await page.evaluate(
              () =>
                new Promise<void>((done) =>
                  requestAnimationFrame(() =>
                    requestAnimationFrame(() => done()),
                  ),
                ),
            );
            assert(
              await item.evaluate((el) => {
                const r = el.getBoundingClientRect();
                return (
                  document.activeElement === el &&
                  el.contains(
                    document.elementFromPoint(
                      r.left + r.width / 2,
                      r.top + r.height / 2,
                    ),
                  )
                );
              }),
              "Reveal " + pos + " after keyboard activation in landscape",
            );
          };
          const offset = () =>
            page.locator(".sheet-window").evaluate((node) => node.scrollTop);
          await page.evaluate(() => window.scrollTo(0, 0));
          await button("Orders").press("Enter");
          await focusedCell("A1");
          await page.keyboard.press("ArrowRight");
          await focusedCell("B1");
          await jump("Orders!B200");
          await focusedCell("B200");
          const saved = await offset();
          assert(saved > 0);
          await button("All sheets").press("Enter");
          const search = page.getByRole("combobox", { name: "Search sheets" });
          await search.fill("Catalog");
          await search.press("Enter");
          await focusedCell("A1");
          await button("Orders").press("Enter");
          await focusedCell("B200");
          assert.equal(await offset(), saved);
          await button("Catalog").press("Enter");
          await page.setViewportSize({ width: 320, height: 640 });
        }
        await jump("'Orders'!$C$2");
        await selected("Orders").waitFor();
        const current = cell("C2");
        await page
          .locator('td[data-column="2"][data-row="1"][aria-selected="true"]')
          .waitFor();
        assert.equal(await current.innerText(), "12");
        assert(
          await current.evaluate((el) => {
            const r = el.getBoundingClientRect();
            return (
              document.activeElement === el &&
              el.contains(
                document.elementFromPoint(
                  r.left + r.width / 2,
                  r.top + r.height / 2,
                ),
              )
            );
          }),
          "A sheet-qualified jump focuses the visible cell",
        );
        const error = main
          ? page.locator(".dattum-address-error")
          : page.locator(".work > [role=alert]");
        let reason: string | undefined;
        for (const text of ["Missing!C2", "Rates!C2", "'Internal'!C2"]) {
          await jump(text);
          await error.waitFor();
          const message = await error.innerText();
          if (reason) assert.equal(message, reason);
          reason = message;
          assert.doesNotMatch(message, /Rates|Internal/);
          assert(await address.evaluate((e) => document.activeElement === e));
          assert.equal(await current.getAttribute("aria-selected"), "true");
          assert(await selected("Orders").isVisible());
          if (main) await address.press("Escape");
        }
        await jump("Orders!B2");
        await error.waitFor({ state: "hidden" });
        await cell("B2").dblclick();
        const input = cell("B2").locator("textarea");
        await input.fill("8");
        await input.press("Enter");
        assert.equal(await cell("C2").innerText(), "Stale");
        await activate(button("Catalog"));
        assert.equal(await cell("C2").innerText(), "Stale");
        await activate(button("Undo"));
        await selected("Catalog").waitFor();
        await activate(button("Orders"));
        assert.equal(await cell("B2").innerText(), "5");
        await activate(button("Redo"));
        assert.equal(await cell("B2").innerText(), "8");
        await review();
        const sourceInfo = page.getByRole("group", { name: "Source workbook" });
        assert.match(
          await sourceInfo.innerText(),
          /original contains 2 hidden worksheets/i,
        );
        assert.doesNotMatch(await sourceInfo.ariaSnapshot(), /Rates|Internal/);
        assert(await button("Download data-only copy").isDisabled());
        assert.equal(await button("Check edited copy").count(), 0);
        await activate(button("Inspect file"));
        const inspection = page.getByRole("dialog", { name: "File contents" });
        await inspection.getByText(/parts · .* connections/).waitFor();
        assert.match(await inspection.innerText(), /hidden worksheets/);
        assert.equal(await inspection.getByLabel("Find a part").count(), 0);
        await activate(button("Close file contents"));
        await inspection.waitFor({ state: "detached" });
        assert.deepEqual(downloads, []);
        const [file] = await Promise.all([
          page.waitForEvent("download"),
          activate(button("Download original")),
        ]);
        const bytes = await readFile(await file.path());
        assert.deepEqual(bytes, source);
        assert.deepEqual(downloads, ["original.xlsx"]);
        if (process.env.DATTUM_OUTPUT && touch)
          await file.saveAs(
            process.env.DATTUM_OUTPUT + "/hidden-original-" + dialect + ".xlsx",
          );
        await activate(button("Go to Catalog"));
        await details.waitFor({ state: "detached" });
        await selected("Catalog").waitFor();

        const parts = unzipSync(source);
        const book = "xl/workbook.xml";
        parts[book] = strToU8(
          strFromU8(parts[book]).replace('activeTab="3"', 'activeTab="2"'),
        );
        await open(
          "Hidden-target.xlsx",
          Buffer.from(zipSync(parts, { mtime: new Date(2000, 0, 1) })),
        );
        await selected("Orders").waitFor();
        assert.equal(await cell("B2").innerText(), "5");
        await review();
        await page
          .getByText(
            "The saved opening tab is hidden. The first visible sheet opens instead.",
            { exact: true },
          )
          .waitFor();
        assert.equal(await button("Go to Catalog").count(), 0);
        assert.deepEqual(downloads, ["original.xlsx"]);
        if (touch && !main) {
          const longName = "WORLDWIDE WHOLESALE ORDERS 2026";
          const wide = unzipSync(
            await readFile("packages/xlsx/fixtures/hidden-transitional.xlsx"),
          );
          wide[book] = strToU8(
            strFromU8(wide[book]).replace(
              'name="Orders"',
              'name="' + longName + '"',
            ),
          );
          await open(
            "Long names.xlsx",
            Buffer.from(zipSync(wide, { mtime: new Date(2000, 0, 1) })),
          );
          const visibleTab = async () => {
            await selected("Catalog").waitFor();
            assert(
              await selected("Catalog").evaluate((el) => {
                const r = el.getBoundingClientRect(),
                  box = el.parentElement!.getBoundingClientRect();
                return (
                  r.left >= box.left - 1 &&
                  r.right <= Math.min(box.right, innerWidth) + 1
                );
              }),
              "Reveal the selected tab after a long visible label",
            );
          };
          await visibleTab();
          await activate(button(longName));
          await jump("Catalog!C2");
          await visibleTab();
          assert.equal(await current.innerText(), "22");
          assert(await current.evaluate((el) => document.activeElement === el));
        }
        assert.deepEqual(errors, []);
        assert.deepEqual(requests, []);
      } finally {
        await page.close();
      }
    }
  }
}

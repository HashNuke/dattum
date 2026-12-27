import { readFile } from "node:fs/promises";
import assert from "node:assert/strict";
import type { Browser, Locator } from "playwright";
import { controls } from "./line-controls.js";
import { fileAction } from "./starter-scenario.js";
import { deferFileRead } from "./local-file-scenario.js";

function fullyVisible(item: Locator) {
  return item.evaluate((node) => {
    const rect = node.getBoundingClientRect();
    const area = node.closest("[role=menu],dialog")!.getBoundingClientRect();
    return (
      rect.left >= Math.max(0, area.left) - 1 &&
      rect.right <= Math.min(window.innerWidth, area.right) + 1 &&
      rect.top >= Math.max(0, area.top) - 1 &&
      rect.bottom <= Math.min(window.innerHeight, area.bottom) + 1 &&
      node.scrollWidth <= node.clientWidth + 1
    );
  });
}

/** Exercise worksheet visibility through the same two entry points a user
 * can reach with a phone or keyboard. Keep the final View item in sight. */
export async function exerciseVisibility(browser: Browser, base: string) {
  const page = await browser.newPage({
    viewport: { width: 320, height: 568 },
    hasTouch: true,
  });
  const errors: Error[] = [];
  const downloads: string[] = [];
  page.on("pageerror", (error) => errors.push(error));
  page.on("download", (file) => downloads.push(file.suggestedFilename()));
  const button = (name: string) =>
    page.getByRole("button", { name, exact: true });
  const item = (name: string) =>
    page.getByRole("menuitem", { name, exact: true });
  const active = (name: string) =>
    page.getByRole("button", { name, exact: true, pressed: true }).waitFor();
  const picker = page.getByRole("dialog", { name: "Hidden sheets" });
  const search = picker.getByRole("combobox", { name: "Search hidden sheets" });
  const all = page.getByRole("dialog", { name: "All sheets" });
  const { cell, action } = controls(page);
  try {
    page.setDefaultTimeout(5000);
    await page.goto(new URL("spreadsheet/", base).href);
    await active("Sales");
    await cell("C2").tap();
    const saved = await cell("C2").innerText();
    await item("View").tap();
    assert(await item("Hidden sheets").isDisabled());
    await item("Hide sheet").tap();
    await active("Inventory");
    await button("Undo hide sheet").waitFor();
    assert.equal(await button("Sales").count(), 0);
    await button("All sheets").tap();
    await all.waitFor();
    assert(await button("Hide sheet").isDisabled());
    assert.match(await all.innerText(), /Keep one worksheet visible/);
    const fit = await Promise.all([
      fullyVisible(button("Hide sheet")),
      fullyVisible(button("Hidden sheets")),
    ]);
    await page.keyboard.press("Escape");
    await page.setViewportSize({ width: 568, height: 320 });
    await item("View").press("ArrowUp");
    const show = item("Hidden sheets");
    await show.waitFor();
    assert(await show.evaluate((el) => el === document.activeElement));
    assert.deepEqual(
      { buttons: fit, selected: await fullyVisible(show) },
      { buttons: [true, true], selected: true },
    );
    await page.keyboard.press("Enter");
    await picker.waitFor();
    assert.equal(await button("Next hidden sheets").count(), 0);
    await search.fill("Sales");
    await search.press("Escape");
    await picker.waitFor({ state: "detached" });
    await active("Inventory");
    await page.setViewportSize({ width: 320, height: 568 });
    await button("All sheets").tap();
    await button("Hidden sheets").tap();
    await search.waitFor();
    await search.press("Enter");
    await active("Inventory");
    await button("Undo show sheet").waitFor();
    await button("Sales").tap();
    await active("Sales");
    assert.equal(await cell("C2").innerText(), saved);
    await action("Undo").click();
    await active("Inventory");
    await fileAction(page, "Download XLSX");
    const disclosure = page.getByRole("dialog", {
      name: "Download hidden sheets?",
    });
    await disclosure.waitFor();
    await disclosure.getByRole("button", { name: "Cancel" }).tap();
    await disclosure.waitFor({ state: "detached" });
    assert.deepEqual(downloads, []);
    await action("Redo").click();
    await button("Sales").waitFor();
    await fileAction(page, "New blank workbook");
    await active("Sheet 1");
    await item("View").tap();
    assert(await item("Hidden sheets").isDisabled());
    assert(await item("Hide sheet").isDisabled());
    await page.keyboard.press("Escape");
    await button("Add sheet").tap();
    await active("Sheet 2");
    await button("All sheets").tap();
    await button("Hide sheet").tap();
    await active("Sheet 1");
    await button("Undo hide sheet").tap();
    await button("Sheet 2").waitFor();
    await page.setViewportSize({ width: 1240, height: 800 });
    await fileAction(page, "Switch to Sales workbook");
    await button("Sales").click();
    await controls(page).enter("C2", "4");
    await item("View").click();
    await item("Hide sheet").click();
    await active("Inventory");
    const pane = page.getByRole("complementary", { name: "Review changes" });
    await item("Edit").click();
    await item("Review changes").click();
    await pane.getByText("Sheet visibility", { exact: true }).waitFor();
    assert.match(
      await pane.innerText(),
      /1 changed cell on a hidden worksheet/,
    );
    assert.doesNotMatch(await pane.ariaSnapshot(), /Sales|Go to C2/);
    await item("View").click();
    assert(await item("Hidden sheets").isDisabled());
    await page.keyboard.press("Escape");
    await pane.getByRole("button", { name: /Close/ }).click();

    // Completing a file read must not replace the menu controller while
    // the user is still comparing hidden sheets in this document.
    await deferFileRead(page);
    const [chooser] = await Promise.all([
      page.waitForEvent("filechooser"),
      fileAction(page, "Open XLSX"),
    ]);
    await chooser.setFiles("packages/xlsx/fixtures/hidden-calc.xlsx");
    await button("Cancel import").waitFor();
    await item("View").click();
    await item("Hidden sheets").click();
    await search.fill("Sales");
    await page.evaluate(() => document.dispatchEvent(new Event("resume-read")));
    await page.getByText("hidden-calc.xlsx is ready.").waitFor();
    assert(await search.evaluate((node) => node === document.activeElement));
    assert.equal(await search.inputValue(), "Sales");
    await search.press("Enter");
    await button("Sales").click();
    assert.equal(await cell("C2").innerText(), "4");
    await item("Edit").click();
    await item("Review changes").click();
    await pane.getByRole("button", { name: "Go to C2", exact: true }).waitFor();
    assert.doesNotMatch(
      await pane.innerText(),
      /Sheet visibility|hidden worksheet/,
    );
    await pane.getByRole("button", { name: /Close/ }).click();
    await button("Switch workbook").click();
    await active("Catalog");
    assert.equal(await button("Sales").count(), 0);
    assert.equal(await button("Rates").count(), 0);
    assert.deepEqual(errors, []);
  } finally {
    await page.close();
  }
}

/** Open a real local file. Showing a tab changes the live count and history
 * without altering the source, lifting import limits or invalidating caches. */
export async function exerciseFileVisibility(browser: Browser, base: string) {
  for (const main of [false, true])
    for (const phone of [false, true]) {
      const page = await browser.newPage({
        viewport: phone
          ? { width: 320, height: 568 }
          : { width: 1240, height: 800 },
        hasTouch: phone,
      });
      const errors: Error[] = [];
      const files: string[] = [];
      page.on("pageerror", (error) => errors.push(error));
      page.on("download", (file) => files.push(file.suggestedFilename()));
      const button = (name: string) =>
        page.getByRole("button", { name, exact: true });
      const item = (name: string) =>
        page.getByRole("menuitem", { name, exact: true });
      const strip = page.getByRole("navigation", { name: "Worksheets" });
      const active = (name: string) =>
        strip
          .getByRole("button", { name, exact: true, pressed: true })
          .waitFor();
      const tabs = () =>
        strip.locator("button[aria-pressed]").allTextContents();
      const activate = (target: Locator) =>
        phone ? target.tap() : target.click();
      const details = page.getByRole("dialog", { name: "Import details" });
      const review = async () => {
        if (main)
          await activate(page.getByRole("button", { name: /^Review import/ }));
        await page.getByRole("group", { name: "Source workbook" }).waitFor();
      };
      const dismiss = async () => {
        if (!main) return;
        await activate(
          details.getByRole("button", { name: "Close", exact: true }),
        );
        await details.waitFor({ state: "detached" });
      };
      const picker = page.getByRole("dialog", { name: "Hidden sheets" });
      const search = picker.getByRole("combobox", {
        name: "Search hidden sheets",
      });
      const name = phone
        ? "hidden-calc.xlsx"
        : main
          ? "hidden-links-strict.xlsx"
          : "hidden-links-transitional.xlsx";
      const original = await readFile("packages/xlsx/fixtures/" + name);
      const count = phone ? 1 : 2;
      const { cell } = controls(page);
      try {
        page.setDefaultTimeout(5000);
        await page.goto(
          new URL(main ? "spreadsheet/" : "demos/workbooks/", base).href,
        );
        if (main) await cell("A1").waitFor();
        else await page.getByText("Ready for offline use").waitFor();
        await page.context().setOffline(true);
        const [file] = await Promise.all([
          page.waitForEvent("filechooser"),
          main ? fileAction(page, "Open XLSX") : activate(button("Open XLSX")),
        ]);
        await file.setFiles({
          name,
          buffer: original,
          mimeType: "application/octet-stream",
        });
        await active("Catalog");
        if (main) {
          const header = page.locator(".import-menu");
          if (phone)
            assert(
              (await header.locator(":scope > button svg").boundingBox())!
                .width >= 18,
              "Keep the review icon legible",
            );
          assert.equal(
            await header.locator("strong").getAttribute("title"),
            name,
          );
          assert(
            await header.evaluate((el) => {
              const file = el.querySelector("strong")!.getBoundingClientRect();
              const review = el
                .querySelector(":scope > button")!
                .getBoundingClientRect();
              return (
                file.width >= 65 &&
                review.right <= innerWidth &&
                document.documentElement.scrollWidth <= innerWidth &&
                window.scrollX === 0
              );
            }),
            "Show the active filename and keep Review import inside the viewport",
          );
        }
        assert.deepEqual(await tabs(), ["Orders", "Catalog"]);
        await activate(button("All sheets"));
        const all = page.getByRole("dialog", { name: "All sheets" });
        await all.waitFor();
        assert.doesNotMatch(
          await all.ariaSnapshot(),
          /Internal|Rates|Hide sheet/,
        );
        await activate(
          all.getByRole("button", { name: "Hidden sheets", exact: true }),
        );
        await search.waitFor();
        await search.fill("Internal");
        await picker.getByText("No matching sheets").waitFor();
        await search.press("Escape");
        await picker.waitFor({ state: "detached" });
        assert(await button("Undo").isDisabled());
        await review();
        await page
          .getByText(count + " hidden in this session.", { exact: false })
          .waitFor();
        await activate(button("Hidden sheets"));
        await search.waitFor();
        assert.doesNotMatch(await picker.ariaSnapshot(), /Internal/);
        await search.fill("rate");
        assert.equal(await picker.getByRole("option").count(), 1);
        await search.press("Enter");
        await picker.waitFor({ state: "detached" });
        await page
          .getByText(count - 1 + " hidden in this session.", { exact: false })
          .waitFor();
        assert(await button("Hidden sheets").isDisabled());
        assert(
          await button("Hidden sheets").evaluate(
            (node) => node === document.activeElement,
          ),
          "Keep focus after showing the last ordinary sheet",
        );
        assert(await button("Download data-only copy").isDisabled());
        assert.equal(await button("Check edited copy").count(), 0);
        await page
          .getByText("The original contains " + count + " hidden worksheet", {
            exact: false,
          })
          .waitFor();
        assert.deepEqual(files, []);
        const [download] = await Promise.all([
          page.waitForEvent("download"),
          activate(button("Download original")),
        ]);
        assert.deepEqual(await readFile(await download.path()), original);
        await dismiss();
        await active("Catalog");
        assert.deepEqual(await tabs(), ["Rates", "Orders", "Catalog"]);
        assert.equal(await cell("C2").innerText(), phone ? "22" : "21");
        await activate(button("Rates"));
        await active("Rates");
        await activate(cell("C2"));
        assert.equal(await cell("C2").innerText(), phone ? "6" : "10");
        assert(
          await page
            .getByLabel("Cell value", { exact: true })
            .evaluate((el) => (el as HTMLTextAreaElement).readOnly),
        );
        await activate(button("Undo"));
        await active("Orders");
        assert.deepEqual(await tabs(), ["Orders", "Catalog"]);
        await activate(button("Redo"));
        await active("Orders");
        await activate(button("Rates"));
        await active("Rates");
        assert.equal(await cell("C2").getAttribute("aria-selected"), "true");
        await activate(button("Undo"));
        await active("Orders");
        if (main) {
          await activate(item("Edit"));
          await activate(item("Review changes"));
          const reviewPane = page.getByRole("complementary", {
            name: "Review changes",
          });
          await reviewPane.getByText("No changes", { exact: true }).waitFor();
          assert.doesNotMatch(
            await reviewPane.ariaSnapshot(),
            /Rates|Internal/,
          );
          await activate(reviewPane.getByRole("button", { name: /Close/ }));
          if (!phone) {
            await deferFileRead(page);
            const [chooser] = await Promise.all([
              page.waitForEvent("filechooser"),
              fileAction(page, "Open XLSX"),
            ]);
            await chooser.setFiles("packages/xlsx/fixtures/hidden-calc.xlsx");
            await button("Cancel import").waitFor();
          }
          await activate(item("View"));
          assert.equal(await item("Hide sheet").count(), 0);
          await activate(item("Hidden sheets"));
          await search.waitFor();
          if (!phone) {
            await page.evaluate(() =>
              document.dispatchEvent(new Event("resume-read")),
            );
            await page.getByText("hidden-calc.xlsx is ready.").waitFor();
            assert(
              await search.evaluate((node) => node === document.activeElement),
            );
          }
          await search.press("Enter");
          await button("Rates").waitFor();
          assert.equal(await cell("C2").innerText(), phone ? "10" : "12");
          await activate(item("Edit"));
          await activate(item("Review changes"));
          await reviewPane
            .getByText("Sheet visibility", { exact: true })
            .waitFor();
          assert.doesNotMatch(await reviewPane.ariaSnapshot(), /Internal/);
          await activate(reviewPane.getByRole("button", { name: /Close/ }));
          await activate(button("Undo show sheet"));
          assert.equal(await button("Rates").count(), 0);
          if (!phone) {
            await button("Switch workbook").click();
            await active("Catalog");
            assert.equal(await cell("C2").innerText(), "22");
            assert.equal(await button("Rates").count(), 0);
          }
        }
        assert.deepEqual(files, ["original.xlsx"]);
        assert.deepEqual(errors, []);
      } finally {
        await page.close();
      }
    }
}

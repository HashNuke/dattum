import assert from "node:assert/strict";
import type { Browser } from "playwright";
import { fileAction } from "./starter-scenario.js";

/** A file review discloses counts without naming the hidden worksheets.
 * Cancellation leaves focus at the grid and the browser download list empty. */
export async function exerciseHiddenOutput(browser: Browser, base: string) {
  const page = await browser.newPage({ hasTouch: true });
  const downloads: string[] = [];
  const errors: Error[] = [];
  page.on("pageerror", (error) => errors.push(error));
  page.on("download", (file) => downloads.push(file.suggestedFilename()));
  try {
    page.setDefaultTimeout(5000);
    await page.goto(new URL("spreadsheet/", base).href);
    const item = (name: string) =>
      page.getByRole("menuitem", { name, exact: true });
    await item("View").click();
    await item("Hide sheet").click();
    await page
      .getByRole("button", { name: "Inventory", pressed: true })
      .waitFor();
    for (const [width, height, choice] of [
      [568, 320, "Cancel"],
      [320, 568, "Close"],
      [1240, 800, "Escape"],
    ] as const) {
      await page.setViewportSize({ width, height });
      const strict = choice === "Close";
      await fileAction(page, strict ? "Download Strict XLSX" : "Download XLSX");
      const dialog = page.getByRole("dialog", {
        name: "Download hidden sheets?",
      });
      await dialog.waitFor();
      const contents = await dialog.innerText();
      assert.match(contents, /1 hidden sheet\b/);
      assert.match(contents, /0 very hidden sheets/);
      assert.match(contents, /Inventory/);
      assert.match(contents, /Formatted XLSX/);
      assert.match(contents, strict ? /Strict/ : /Transitional/);
      assert.match(contents, /Anyone.*read/);
      assert.match(contents, /without saved results/);
      assert.match(contents, /reopen.*save.*edit/i);
      assert.doesNotMatch(
        await dialog.ariaSnapshot(),
        /Sales|Tea|Coffee|checkbox/,
      );
      assert.equal(
        await dialog
          .getByRole("button", { name: "Cancel" })
          .evaluate((n) => n === document.activeElement),
        true,
      );
      assert(
        await dialog.evaluate((node) => {
          const details = node.querySelector(".confirmation-effects")!;
          const box = details.getBoundingClientRect();
          const facts = node.querySelector("dl")!.getBoundingClientRect();
          const buttons = Array.from(node.querySelectorAll("button"));
          return (
            facts.top >= box.top - 1 &&
            facts.bottom <= box.bottom + 1 &&
            details.scrollWidth <= details.clientWidth + 1 &&
            buttons.every((button) => {
              const rect = button.getBoundingClientRect();
              return (
                rect.top >= 0 &&
                rect.left >= 0 &&
                rect.right <= innerWidth &&
                rect.bottom <= innerHeight
              );
            })
          );
        }),
        "Show the opening tab and both counts together with reachable choices at " +
          width,
      );
      const details = dialog.getByRole("region", { name: "Download details" });
      if (height >= 568) {
        assert(
          await details.evaluate(
            (node) => node.scrollHeight <= node.clientHeight + 1,
          ),
          "Fit the disclosure without scrolling at " + width,
        );
      } else {
        await details.focus();
        await details.press("End");
        await page.waitForFunction(() => {
          const n = document.querySelector(".confirmation-effects")!;
          return n.scrollHeight - n.clientHeight - n.scrollTop < 2;
        });
      }
      if (choice === "Escape") await page.keyboard.press(choice);
      else
        await dialog.getByRole("button", { name: choice, exact: true }).tap();
      await dialog.waitFor({ state: "detached" });
      await page.locator("td:focus").waitFor();
      assert.deepEqual(downloads, []);
    }
    assert.deepEqual(errors, []);
  } finally {
    await page.close();
  }
}

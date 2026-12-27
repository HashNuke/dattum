import { exerciseCopyPane } from "./clipboard-pane-scenario.js";
import assert from "node:assert/strict";
import type { Browser, Page } from "playwright";
import { controls } from "./line-controls.js";
import { fileAction } from "./starter-scenario.js";

async function jumpDialog(page: Page) {
  const { menu } = controls(page);
  await menu("Go to").click();
  await menu("Go to cell").press("Enter");
  const dialog = page.getByRole("dialog", { name: "Go to cell", exact: true });
  const input = dialog.getByRole("textbox", { name: "Cell address" });
  await input.waitFor();
  assert(await input.evaluate((el) => el === document.activeElement));
  return { input, dialog };
}
async function exerciseJumps(page: Page) {
  const { label, cell } = controls(page);
  const { input, dialog } = await jumpDialog(page);
  for (const invalid of ["A0", "XFE1", "A1048577", "Sales!C2", "A1:A2"]) {
    await input.fill(invalid);
    await input.press("Enter");
    await dialog.getByRole("alert").waitFor();
    assert.equal(await label.inputValue(), "C2");
  }
  await input.press("Escape");
  await dialog.waitFor({ state: "detached" });
  assert(await cell("C2").evaluate((el) => el === document.activeElement));
  for (const sample of [true, false]) {
    if (!sample) await fileAction(page, "New blank workbook");
    for (const [text, at] of [
      [" $z$50000 ", "Z50000"],
      ["xfd1048576", "XFD1048576"],
      ["A1", "A1"],
    ]) {
      const { input, dialog } = await jumpDialog(page);
      await input.fill(text);
      await input.press("Enter");
      await dialog.waitFor({ state: "detached" });
      assert.equal(await label.inputValue(), at);
      const td = page.locator('td[tabindex="0"]');
      assert(await td.evaluate((el) => el === document.activeElement));
      const visible = await td.evaluate((el) => {
        const r = el.getBoundingClientRect(),
          box = el.closest(".dattum-viewport")!.getBoundingClientRect(),
          corner = el
            .closest("table")!
            .querySelector("th")!
            .getBoundingClientRect();
        return Math.max(
          corner.right - r.left,
          corner.bottom - r.top,
          r.right - box.right,
          r.bottom - box.bottom,
        );
      });
      assert(visible < 1, at + " is clipped by " + visible + "px");
      assert((await page.locator("tbody td").count()) <= 80 * 26);
      if (at === "Z50000") {
        await page.keyboard.type("19");
        await page.keyboard.press("Enter");
        assert.equal(await label.inputValue(), "Z50001");
      }
    }
  }
  await fileAction(page, "Switch to Sales workbook");
  assert.equal(await label.inputValue(), "A1");
}
/** Navigate the full coordinate space using the existing bounded projection. */
export async function exerciseClipboardAndJump(browser: Browser, base: string) {
  for (const touch of [false, true]) {
    const page = await browser.newPage({
      viewport: { width: touch ? 375 : 1240, height: 800 },
      hasTouch: touch,
    });
    const errors: Error[] = [];
    page.on("pageerror", (error) => errors.push(error));
    page.setDefaultTimeout(5000);
    try {
      await page.goto(new URL("spreadsheet/", base).href);
      await exerciseJumps(page);
      await exerciseCopyPane(page, touch);
      assert.deepEqual(errors, []);
    } finally {
      await page.close();
    }
  }
}

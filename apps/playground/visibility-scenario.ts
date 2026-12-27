import assert from "node:assert/strict";
import type { Browser, Locator } from "playwright";
import { controls } from "./line-controls.js";
import { fileAction } from "./starter-scenario.js";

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
    await page.getByText(/Show all hidden sheets or undo Hide/).waitFor();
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
    assert.deepEqual(errors, []);
  } finally {
    await page.close();
  }
}

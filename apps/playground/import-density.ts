import assert from "node:assert/strict";
import type { Page } from "playwright";

/** The virtual importer keeps compact metrics when headings are recycled and resized. */
export async function checkImportDensity(page: Page, touch: boolean) {
  const cell = page.locator("tbody td").first();
  const corner = page.locator("thead th").first();
  const height = touch ? 28 : 24;
  assert.equal((await cell.boundingBox())!.height, height);
  assert.equal((await corner.boundingBox())!.height, height);
  assert.equal((await corner.boundingBox())!.width, touch ? 44 : 36);
  assert((await cell.boundingBox())!.width <= 108);
  assert((await cell.boundingBox())!.width >= 88);
  const row = page.getByRole("separator", {
    name: "Resize row 1",
    exact: true,
  });
  await row.press("ArrowDown");
  assert((await cell.boundingBox())!.height > height);
  await row.press("Home");
  assert.equal((await cell.boundingBox())!.height, height);
  const column = page.getByRole("separator", {
    name: "Resize column A",
    exact: true,
  });
  const width = (await cell.boundingBox())!.width;
  await column.press("ArrowRight");
  assert((await cell.boundingBox())!.width > width);
  await column.press("Home");
  assert.equal((await cell.boundingBox())!.width, width);
  const viewport = page.locator(".sheet-window");
  await viewport.focus();
  await viewport.evaluate((el) => (el.scrollTop = 1800));
  await page.locator("td[tabindex='0']").waitFor({ state: "detached" });
  await page.keyboard.press("F10");
  await page.keyboard.press("Escape");
  assert(await viewport.evaluate((el) => el === document.activeElement));
  const visible = page.locator("tbody tr").nth(6).locator("td").nth(1);
  await visible.click({ button: "right" });
  await page.getByRole("menu", { name: "Selection" }).waitFor();
  await page.keyboard.press("Escape");
  assert(await visible.evaluate((el) => el === document.activeElement));
  await page.getByLabel("Go to cell", { exact: true }).fill("A1");
  await page.getByLabel("Go to cell", { exact: true }).press("Enter");
  await page.locator("td[data-row='0'][data-column='0']").waitFor();
}

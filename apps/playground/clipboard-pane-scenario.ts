import assert from "node:assert/strict";
import type { Page } from "playwright";
import { controls } from "./line-controls.js";
import { fileAction } from "./starter-scenario.js";

/** Inspect live selections, then hold a permission prompt across document changes. */
export async function exerciseCopyPane(page: Page, touch: boolean) {
  const { cell, menu, enter } = controls(page);
  const pane = page.getByRole("complementary", { name: "Copy options" });
  const button = (name: string) =>
    pane.getByRole("button", { name, exact: true });
  const choose = pane.getByLabel("Copy format");
  const values = pane.getByLabel("Copy values");
  const text = pane.getByLabel("Copy preview");
  const launch = async () => {
    await menu("Edit").click();
    if (touch) await menu("Copy options").tap();
    else await menu("Copy options").press("Enter");
    await choose.waitFor();
  };
  const preview = async () => {
    await button("Preview copy").click();
    return text.inputValue();
  };
  const copy = button("Copy selection");
  await cell("F2").click();
  await launch();
  assert.equal(await preview(), "12.5%");
  assert(
    await text.evaluate((el) => {
      const rect = el.getBoundingClientRect();
      const area = el.closest(".pane-content")!.getBoundingClientRect();
      return rect.bottom <= area.bottom + 1 && rect.top >= area.top - 1;
    }),
    "Preview should be visible without searching down the pane",
  );
  assert.match(await pane.innerText(), /1 row × 1 column ·/);
  await values.selectOption("raw");
  assert.equal(await preview(), "0.125");
  await cell("E2").click();
  assert.equal(await text.count(), 0);
  await values.selectOption("display");
  assert.equal(await preview(), "$9.00");
  const source = pane.getByLabel("Include formula source");
  await source.check();
  assert.equal(await preview(), "'=C2*D2");
  await pane.getByLabel("Prefix formula-like text").uncheck();
  assert.equal(await preview(), "=C2*D2");
  await source.uncheck();
  await choose.selectOption("json");
  await values.selectOption("raw");
  assert.deepEqual(JSON.parse(await preview()).rows, [
    [{ type: "number", value: 9 }],
  ]);
  await cell("C2").dblclick();
  assert(await copy.isDisabled());
  assert(await button("Preview copy").isDisabled());
  await page.keyboard.press("Escape");
  await page.keyboard.press("Control+Space");
  await button("Preview copy").click();
  await pane.getByText(/10,000 cells/).waitFor();
  await enter("A12", 'Blue, "tea"');
  await cell("A12").click();
  await choose.selectOption("csv");
  assert.equal(await preview(), '"Blue, ""tea"""');
  await page.evaluate(() =>
    Object.defineProperty(navigator, "clipboard", {
      configurable: true,
      value: undefined,
    }),
  );
  await copy.click();
  await pane.getByText(/manual copy/i).waitFor();
  assert.equal(await text.inputValue(), '"Blue, ""tea"""');
  if (!touch) {
    await choose.selectOption("html");
    await page.evaluate(
      'Object.defineProperty(window, "ClipboardItem", {configurable: true, value: class {constructor(entries) {this.entries = entries}}})',
    );
    await page.evaluate(() => {
      Object.defineProperty(navigator, "clipboard", {
        configurable: true,
        value: {
          async write([item]: { entries: Record<string, Blob> }[]) {
            const { dataset } = document.documentElement;
            dataset.html = await item.entries["text/html"].text();
            dataset.plain = await item.entries["text/plain"].text();
          },
        },
      });
    });
    await copy.click();
    await page.waitForFunction(() => !!document.documentElement.dataset.plain);
    const payload = await page.evaluate(() => ({
      ...document.documentElement.dataset,
    }));
    assert(payload.html?.includes("<table>"));
    assert.equal(payload.plain, '"Blue, ""tea"""');
    await choose.selectOption("csv");
    await page.evaluate(() => {
      Object.defineProperty(navigator, "clipboard", {
        configurable: true,
        value: {
          writeText() {
            return new Promise<void>((resolve, reject) => {
              window.addEventListener(
                "settle-copy",
                (event) =>
                  (event as CustomEvent<boolean>).detail
                    ? resolve()
                    : reject(Error("denied")),
                { once: true },
              );
            });
          },
        },
      });
    });
    await copy.click();
    const notice = page.locator(".clipboard-notice");
    await notice.getByText(/Sales workbook · Sales · A12/).waitFor();
    await cell("B2").click();
    await page.keyboard.press("Control+c");
    await fileAction(page, "New blank workbook");
    await launch();
    assert(await copy.isDisabled());
    assert.equal(await preview(), "");
    await cell("C3").dblclick();
    const edit = page.locator("td textarea");
    await edit.fill("stay");
    await page.evaluate(() =>
      window.dispatchEvent(new CustomEvent("settle-copy", { detail: false })),
    );
    await notice
      .getByText(/could not copy.*Sales workbook · Sales · A12/i)
      .waitFor();
    assert(await edit.evaluate((el) => document.activeElement === el));
    assert.equal(await edit.inputValue(), "stay");
    await edit.press("Escape");
    await copy.click();
    await notice.getByText(/Book 2 · Sheet 1 · C3/).waitFor();
    page.once("dialog", (d) => d.accept());
    await fileAction(page, "Close workbook");
    await page.evaluate(() =>
      window.dispatchEvent(new CustomEvent("settle-copy", { detail: true })),
    );
    await notice.getByText(/copied.*Book 2 · Sheet 1 · C3/i).waitFor();
    await notice.getByRole("button").click();
    assert(!(await notice.count()));
  }
  const picker = page.waitForEvent("filechooser");
  await fileAction(page, "Open XLSX");
  await (await picker).setFiles("packages/xlsx/fixtures/stock.xlsx");
  if (touch) {
    const activate = page.getByRole("button", { name: "Switch workbook" });
    await activate.waitFor();
    assert(await activate.isDisabled());
    await button("Close copy options").click();
    await activate.click();
  }
  await page.getByRole("button", { name: "Orders", exact: true }).click();
  await cell("C2").click();
  await launch();
  assert.equal(await source.count(), 0);
  assert.equal(await preview(), "10");
  await pane
    .getByText(/unverified/)
    .first()
    .waitFor();
  await button("Close copy options").click();
  assert(await cell("C2").evaluate((el) => el === document.activeElement));
  const destination = page.getByLabel("Go to cell", { exact: true });
  await destination.fill("$xfd$1048576");
  await destination.press("Enter");
  await launch();
  const last = page.locator(
    'td[tabindex="0"][data-row="1048575"][data-column="16383"]',
  );
  await last.waitFor();
  assert(
    await last.evaluate((el) => {
      const cell = el.getBoundingClientRect();
      const box = el.closest(".sheet-window")!.getBoundingClientRect();
      return cell.bottom <= box.bottom + 1 && cell.right <= box.right + 1;
    }),
    "Keep the current selection visible beside the panel",
  );
  assert(await choose.evaluate((el) => el === document.activeElement));
}

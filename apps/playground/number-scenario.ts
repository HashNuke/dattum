import assert from "node:assert/strict";
import type { Page } from "playwright";

/** Compare identical raw values with different codes, then confirm a scalar paste. */
export async function exerciseNumbers(p: Page) {
  const toolbar = p.getByRole("toolbar", { name: "Home" });
  const tool = (name: string) =>
    toolbar.getByRole("button", { name, exact: true });
  const format = tool("Number format");
  const pick = async (label: string) => {
    await format.click();
    await p.getByRole("menuitemradio", { name: label, exact: true }).click();
  };
  const cell = (column: number) =>
    p.locator('td[data-row="1"][data-column="' + column + '"]');
  const rate = cell(5),
    withTax = cell(6),
    raw = cell(7),
    percent = cell(8);
  const bar = p.getByLabel("Cell value", { exact: true });
  const header = (name: string) =>
    p.locator("thead th").filter({ hasText: new RegExp("^" + name + "$") });
  const label = p.getByRole("textbox", { name: "Name box", exact: true });
  const scroll = p.locator(".dattam-viewport");
  await scroll.evaluate((el) => (el.scrollTop = 1800));
  await header("F").click();
  assert((await scroll.evaluate((el) => el.scrollTop)) > 1200);
  await p.keyboard.press("Escape");
  assert.equal(await label.inputValue(), "F2");
  assert(
    await rate.evaluate(
      (cell) =>
        cell.getBoundingClientRect().top >=
        cell.closest("table")!.querySelector("th")!.getBoundingClientRect()
          .bottom -
          1,
    ),
    "Escape must reveal the active row below sticky headers",
  );
  await header("F").click();
  assert.equal(await label.inputValue(), "F:F");
  assert.equal(await header("F").getAttribute("aria-selected"), "true");
  assert.equal(await format.innerText(), "Percentage (0.0%)");
  await scroll.evaluate((el) => (el.scrollTop = 1800));
  await pick("General");
  assert(
    (await scroll.evaluate((el) => el.scrollTop)) > 1200,
    "Changing a column format must preserve vertical scroll",
  );
  assert.equal(await rate.innerText(), "0.125");
  assert.equal(await withTax.innerText(), "$20.25");
  await tool("Undo").click();
  assert(
    (await scroll.evaluate((el) => el.scrollTop)) > 1200,
    "Undoing a column format must preserve vertical scroll",
  );
  assert.equal(await rate.innerText(), "12.5%");
  await rate.click();
  assert.equal(await format.innerText(), "Percentage (0.0%)");
  assert.equal(await rate.innerText(), "12.5%");
  assert.equal(await bar.inputValue(), "0.125");
  const type = async (column: number, text: string) => {
    await cell(column).click();
    await p.keyboard.type(text);
    await p.keyboard.press("Enter");
  };
  await type(5, "10%");
  assert.equal(await withTax.innerText(), "$19.80");
  await tool("Undo").click();
  assert.equal(await withTax.innerText(), "$20.25");
  await type(7, "0.125");
  await raw.click();
  assert.equal(await raw.innerText(), "0.125");
  assert.equal(await format.innerText(), "General");
  await tool("Percent style").click();
  assert.equal(await raw.innerText(), "12.5%");
  await raw.dblclick();
  assert.equal(await raw.locator("textarea").inputValue(), "0.125");
  await p.keyboard.press("Escape");
  await pick("General");
  assert.equal(await raw.innerText(), "0.125");
  await type(8, "10");
  await percent.click();
  await pick("Percentage (0%)");
  assert.equal(await percent.innerText(), "1000%");
  await percent.press("F2");
  await p.keyboard.press("Control+a");
  await p.keyboard.press("Backspace");
  await p.keyboard.press("Enter");
  await type(8, "10");
  assert.equal(await percent.innerText(), "10%");
  await raw.click();
  await p.keyboard.press("Shift+ArrowRight");
  assert.equal(await format.innerText(), "Mixed");
  const fields = cell(9);
  await fields.click();
  await fields.evaluate((td) => {
    const data = new DataTransfer();
    data.setData("text/plain", "007\tTRUE\t=1+2\t0.5\t45352");
    td.dispatchEvent(
      new ClipboardEvent("paste", {
        clipboardData: data,
        bubbles: true,
        cancelable: true,
      }),
    );
  });
  await p.getByText(/text "007".*boolean true.*text "=1\+2"/).waitFor();
  await p.getByRole("button", { name: "Confirm paste", exact: true }).click();
  assert.equal(await cell(11).innerText(), "=1+2");
  await cell(12).click();
  await pick("Time");
  assert.equal(await cell(12).innerText(), "12:00:00");
  await cell(13).click();
  await pick("Date");
  assert.equal(await cell(13).innerText(), "2024-03-01");
  await type(15, "0.125");
  await cell(15).click();
  await p.keyboard.press("Control+Space");
  assert.equal(await label.inputValue(), "P:P");
  await p.keyboard.press("Shift+ArrowRight");
  assert.equal(await label.inputValue(), "P:Q");
  await header("R").click({ modifiers: ["Shift"] });
  assert.equal(await label.inputValue(), "P:R");
  assert.equal(await p.locator('thead th[aria-selected="true"]').count(), 3);
  assert.equal(await p.locator("td[aria-selected=true]").count(), 240);
  await tool("Percent style").click();
  assert.equal(await cell(15).innerText(), "12.5%");
  await p.locator('td[tabindex="0"]').press("Escape");
  assert.equal(await label.inputValue(), "P2");
  await pick("General");
  assert.equal(await cell(15).innerText(), "0.125");
  await p.locator('td[data-column="15"][data-row="2"]').click();
  await p.keyboard.type("10");
  await p.keyboard.press("Enter");
  assert.equal(
    await p.locator('td[data-column="15"][data-row="2"]').innerText(),
    "10.0%",
  );
  await type(16, "007");
  assert.equal(await cell(16).innerText(), "007");
  await header("P").click();
  assert.equal(await format.innerText(), "Mixed");
  const handle = header("Q").getByRole("separator");
  const width = Number(await handle.getAttribute("aria-valuenow"));
  await handle.press("ArrowRight");
  assert(Number(await handle.getAttribute("aria-valuenow")) > width);
  assert.equal(await label.inputValue(), "P:P");
  await handle.press("Home");
  await header("P").click();
  for (let i = 0; i < 9; i++) await p.keyboard.press("Shift+ArrowRight");
  assert.equal(await label.inputValue(), "P:Y");
  assert(
    await header("Y").evaluate(
      (th) =>
        th.getBoundingClientRect().right <=
        th.closest(".dattam-viewport")!.getBoundingClientRect().right + 1,
    ),
    "Moving edge of a column selection should stay visible",
  );
  await p.keyboard.press("Escape");
}

/** Scroll to the Number group on a narrow ribbon and restore the original rate. */
export async function phoneNumbers(p: Page) {
  const toolbar = p.getByRole("toolbar", { name: "Home" });
  const format = toolbar.getByRole("button", { name: "Number format" });
  const rate = p.locator('td[data-column="5"][data-row="1"]');
  await rate.click();
  const start = (await format.boundingBox())!.width;
  await format.click();
  await p.getByRole("menuitemradio", { name: "General", exact: true }).click();
  assert.equal(await rate.innerText(), "0.125");
  assert.equal(
    (await format.boundingBox())!.width,
    start,
    "The toolbar must stay still as format changes",
  );
  await toolbar.getByRole("button", { name: "Undo", exact: true }).click();
  assert.equal(await rate.innerText(), "12.5%");
}

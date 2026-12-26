import assert from "node:assert/strict";
import type { Page } from "playwright";

function listControls(p: Page) {
  const panel = p.getByRole("complementary", { name: "Sort and filter" });
  const table = p.getByRole("grid", { name: "Filtered records" });
  const button = (name: string) => p.getByRole("button", { name, exact: true });
  const sheet = (row: number, column: number) =>
    p.locator(
      `.workspace-sheet td[data-row="${row - 1}"][data-column="${column - 1}"]`,
    );
  async function open() {
    await p.getByRole("menuitem", { name: "Data", exact: true }).click();
    await p
      .getByRole("menuitem", { name: "Sort and filter", exact: true })
      .press("Enter");
    await panel.waitFor();
  }
  const range = panel.getByLabel("List range");
  const check = panel.getByLabel("First row has headers");
  const records = table.locator("tbody tr");
  const ids = async () => records.locator("th").allTextContents();
  async function filter(name: string, op: string, text: string) {
    await button("Filter " + name).click();
    await p.getByLabel("Condition", { exact: true }).selectOption(op);
    await p.getByLabel("Filter value").fill(text);
    await button("Apply filter").click();
    await p.getByLabel("Filter value").press("Escape");
  }
  return {
    panel,
    table,
    button,
    sheet,
    open,
    range,
    check,
    records,
    ids,
    filter,
  };
}

/** The sample has C2 edited to 4, for a total of 99 before applying a view. */
export async function exerciseSalesList(p: Page) {
  const {
    panel,
    table,
    button,
    sheet,
    open,
    range,
    check,
    records,
    ids,
    filter,
  } = listControls(p);
  await sheet(2, 3).click();
  await open();
  assert.equal(await range.inputValue(), "A1:G9");
  assert(await check.isChecked());
  await range.fill("A1:F7");
  await check.uncheck();
  await button("Inventory").click();
  assert.equal(await range.inputValue(), "A1:E5");
  assert(await check.isChecked());
  await button("Sales").click();
  await range.fill("G9:A1");
  await button("Open list").click();
  await panel.getByRole("alert").waitFor();
  await range.fill("A1:G9");
  await range.press("Enter");
  await table.waitFor();
  assert.deepEqual(await ids(), ["2", "3", "4", "5", "6", "7", "8", "9"]);
  assert(await button("Sort Amount").isDisabled());
  assert(await button("Filter With tax").isDisabled());
  const first = (column: number) =>
    records
      .first()
      .locator("td")
      .nth(column - 1);
  await first(5).dblclick();
  assert.equal(await first(5).locator("textarea").count(), 0);
  assert.match(
    await p.locator('.dattam-filter [role="alert"]').innerText(),
    /Formula/,
  );
  await button("Sort Units").press("Enter");
  assert.deepEqual(await ids(), ["3", "5", "7", "4", "8", "9", "2", "6"]);
  await button("Sort Units").press("Enter");
  assert.deepEqual(await ids(), ["2", "6", "4", "8", "9", "5", "7", "3"]);
  await filter("Region", "equals", "East");
  await filter("Units", "gt", "2");
  assert.deepEqual(await ids(), ["2", "8"]);
  await first(4).dblclick();
  const raw = table.getByLabel("Edit cell");
  assert.equal(await raw.inputValue(), "4.5");
  assert(await button("Back to sheet").isDisabled());
  await raw.fill("bad");
  await raw.press("Enter");
  assert.match(
    await p.locator('.dattam-filter [role="alert"]').innerText(),
    /number/,
  );
  await button("Cancel edit").click();
  assert.equal(await first(4).innerText(), "$4.50");
  await first(3).click();
  for (const key of ["Shift+ArrowRight", "Shift+ArrowRight", "Shift+ArrowDown"])
    await p.keyboard.press(key);
  assert.equal(
    await table.locator("td:focus").evaluate((td) => {
      const data = new DataTransfer();
      td.dispatchEvent(
        new ClipboardEvent("copy", {
          bubbles: true,
          cancelable: true,
          clipboardData: data,
        }),
      );
      return data.getData("text/plain");
    }),
    "4\t$4.50\t$18.00\r\n3\t$3.00\t$9.00",
  );
  await first(3).click();
  await p.keyboard.press("F2");
  await raw.fill("2");
  await button("Save edit").click();
  assert.deepEqual(await ids(), ["8"]);
  await p.getByText(/Edited row 2 is hidden/).waitFor();
  await button("Undo").click();
  assert.deepEqual(await ids(), ["2", "8"]);
  await button("Redo").click();
  assert.deepEqual(await ids(), ["8"]);
  assert.equal(
    await table.locator("td:focus").count(),
    1,
    "history must return focus to a list cell",
  );
  await filter("Units", "gt", "20");
  assert.deepEqual(await ids(), []);
  await p.getByText(/No matches/).waitFor();
  await button("Clear filters").click();
  assert.equal(
    await table.locator("td:focus").count(),
    1,
    "clearing filters restores focus",
  );
  assert.equal((await ids()).length, 8);
  await button("Back to sheet").click();
  assert.equal(await sheet(2, 3).innerText(), "2");
  assert.equal(await sheet(2, 5).innerText(), "$9.00");
  assert.equal(await sheet(10, 5).innerText(), "$90.00");
  assert(await sheet(2, 3).evaluate((e) => e === document.activeElement));
  await button("Undo").click();
  assert.equal(await sheet(10, 5).innerText(), "$99.00");
  await sheet(2, 1).click();
  await open();
  await range.fill("A1:A2");
  await button("Open list").click();
  await table.locator("td").first().dblclick();
  await raw.fill("");
  await raw.press("Enter");
  await p.locator('.dattam-filter [role="alert"]').waitFor();
  assert(
    await button("Back to sheet").evaluate((e) => e === document.activeElement),
    "retirement must move focus to Back",
  );
  await p.keyboard.press("Escape");
  await button("Undo").click();
  assert.equal(await sheet(2, 1).innerText(), "East");
}

export async function exerciseBlankList(p: Page) {
  const { sheet, open, range, check, button, records, ids } = listControls(p);
  for (const [row, text] of [
    [11, "Tea"],
    [12, "Cake"],
  ] as const) {
    await sheet(row, 3).click();
    await p.keyboard.type(text);
    await p.keyboard.press("Enter");
  }
  await sheet(11, 3).click();
  await p.keyboard.press("Shift+ArrowDown");
  await open();
  assert.equal(await range.inputValue(), "C11:C12");
  await check.uncheck();
  await button("Open list").click();
  await button("Sort C").click();
  assert.deepEqual(await ids(), ["12", "11"]);
  await records.first().locator("td").click();
  await p.keyboard.type("Milk");
  await p.keyboard.press("Enter");
  await button("Back to sheet").click();
  assert.equal(await sheet(12, 3).innerText(), "Milk");
  assert.equal(await sheet(11, 3).innerText(), "Tea");
  await sheet(10, 3).click();
  await p.keyboard.type("Item");
  await p.keyboard.press("Enter");
  await sheet(10, 3).click();
  await p.keyboard.press("Shift+ArrowDown");
  await p.keyboard.press("Shift+ArrowDown");
  await open();
  await button("Open list").click();
  await button("Undo").click();
  assert.match(
    await p.locator('.dattam-filter [role="alert"]').innerText(),
    /header/i,
  );
  assert(
    await button("Back to sheet").evaluate((e) => e === document.activeElement),
  );
  await p.keyboard.press("Escape");
  for (let i = 0; i < 3; i++) await button("Undo").click();
  assert.equal(await sheet(11, 3).innerText(), "");
}

import assert from "node:assert/strict";
import type { Page } from "playwright";

/** Rehearse the public instructions against the actual starter documents. */
export async function exerciseTasks(p: Page, base: string) {
  const click = (name: string) =>
    p.getByRole("button", { name, exact: true }).click();
  const cell = (row: number, column: number) =>
    p.locator(
      'td[data-row="' +
        (row - 1) +
        '"][data-column="' +
        (column - 1) +
        '"]:visible',
    );
  async function visit(name: string) {
    await p.goto(new URL("demos/" + name + "/", base).href);
    const details = p.getByText("Developer details", { exact: true });
    await details.waitFor();
    assert.equal(
      await details.evaluate((s) => s.closest("details")?.open),
      false,
      name,
    );
    await click("Show steps");
    await p.locator("#task-steps p").waitFor();
    await click("Hide steps");
  }
  async function replace(column: number, value: string) {
    // Following an edit-in-place instruction should fail this check. Typing
    // replaces the value only if the cell is selected and not already editing.
    await cell(2, column).click();
    await p.keyboard.type(value);
    await p.keyboard.press("Enter");
    assert.equal(await cell(2, column).innerText(), value);
  }
  await visit("workbooks");
  await click("Open formula sample");
  await click("Orders");
  async function selectC2() {
    await p.getByLabel("Go to cell").fill("C2");
    await click("Go");
  }
  await selectC2();
  assert.match(
    await p.locator("[data-expression]").innerText(),
    /unverified · 10/,
  );
  await replace(2, "8");
  await selectC2();
  assert.match(await p.locator("[data-expression]").innerText(), /stale · 10/);

  await visit("ranges");
  await cell(2, 2).click();
  await cell(3, 3).click({ modifiers: ["Shift"] });
  await p.getByLabel("Tab-separated values").fill("-1\t12\n18\t14");
  await click("Preview paste");
  await p.getByRole("alert").filter({ hasText: /stock/i }).waitFor();
  assert.equal(await cell(2, 2).innerText(), "24");
  await p.getByLabel("Tab-separated values").fill("31\t12\n18\t14");
  await click("Preview paste");
  await click("Confirm paste");
  const stock = () =>
    Promise.all([cell(2, 2).innerText(), cell(3, 2).innerText()]);
  assert.deepEqual(await stock(), ["31", "18"]);
  await click("Undo");
  assert.deepEqual(await stock(), ["24", "16"]);

  await visit("formulas");
  await replace(3, "4");
  assert.equal(await cell(2, 5).innerText(), "18");
  assert.equal(await cell(6, 5).innerText(), "49.5");

  await visit("formatting");
  const format = p.getByRole("combobox", { name: "Number format" });
  await cell(2, 1).click();
  await format.selectOption("General");
  assert.equal(await cell(2, 1).innerText(), "0.125");
  await format.selectOption("0.0%");
  assert.equal(await cell(2, 1).innerText(), "12.5%");
  assert.equal(
    await p.getByLabel("Cell value", { exact: true }).inputValue(),
    "0.125",
  );

  await visit("pivots");
  await p.getByLabel("Units in C2").fill("4");
  await click("Save C2");
  await click("Refresh pivot");
  await p.getByText("Grand total $49.50", { exact: true }).waitFor();

  await visit("filters");
  await click("Filter Item");
  await p.getByLabel("Condition").selectOption("contains");
  await p.getByLabel("Filter value").fill("tea");
  await p.keyboard.press("Enter");
  await click("Sort Stock");
  assert.deepEqual(
    await p.locator("tbody tr td:first-of-type").allInnerTexts(),
    ["Green tea", "Tea"],
  );
}

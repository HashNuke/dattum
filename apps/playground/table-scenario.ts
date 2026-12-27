import { checkWriterDialect } from "../../packages/xlsx/writer-contract.js";
import { readFile } from "node:fs/promises";
import { decodeXlsx } from "../../packages/xlsx/src/import.js";
import { createCalculation, createWorkbookEditor } from "@dattum/core";
import assert from "node:assert/strict";
import type { Page } from "playwright";

function controls(p: Page) {
  const button = (name: string) => p.getByRole("button", { name, exact: true });
  const data = async (name: string) => {
    await p.getByRole("menuitem", { name: "Data", exact: true }).click();
    await p.getByRole("menuitem", { name, exact: true }).press("Enter");
  };
  const cell = (at: string) =>
    p.locator(
      `td[data-column="${at.charCodeAt(0) - 65}"][data-row="${Number(at.slice(1)) - 1}"]`,
    );
  const pane = p.getByRole("complementary");
  const field = (name: string) =>
    name.endsWith("factor")
      ? pane.getByRole("combobox", { name, exact: true })
      : pane.getByLabel(name, { exact: true });
  const create = async () => {
    await button("Review table").click();
    const confirm = button("Create table");
    await confirm.hover();
    assert.equal(
      await confirm.evaluate((e) => getComputedStyle(e).color),
      "rgb(255, 255, 255)",
      "Keep the primary action legible on hover",
    );
    await confirm.click();
  };
  return { button, data, cell, pane, field, create };
}

/** Download the active document, inspect the real file and open it through
 * the offline worker. Closing the import must leave the author's undo stack intact. */
async function checkStrictTable(
  p: Page,
  name: string,
  range: string,
  formula: string,
) {
  const source = await p.getByRole("main").getAttribute("aria-label");
  assert(source);
  const action = async (label: string) => {
    for (const command of ["File", label])
      await p
        .getByRole("menuitem", { name: command, exact: true })
        .press("Enter");
  };
  const button = (name: string) => p.getByRole("button", { name, exact: true });
  const [file] = await Promise.all([
    p.waitForEvent("download"),
    action("Download Strict XLSX"),
  ]);
  const bytes = await readFile(await file.path());
  checkWriterDialect(bytes, "strict");
  if (process.env.DATTUM_OUTPUT)
    await file.saveAs(
      process.env.DATTUM_OUTPUT + "/" + name.toLowerCase() + "-strict.xlsx",
    );
  const [choice] = await Promise.all([
    p.waitForEvent("filechooser"),
    action("Open XLSX"),
  ]);
  const filename = name + "-strict.xlsx";
  await choice.setFiles({
    name: filename,
    mimeType: "application/octet-stream",
    buffer: bytes,
  });
  await p.getByRole("main", { name: filename, exact: true }).waitFor();
  await p.getByRole("button", { name: /^Review import/ }).click();
  const info = p.getByRole("group", { name: "Source workbook" });
  await info.getByText("XLSX Strict", { exact: true }).waitFor();
  const tables = info.getByText("1 table", { exact: true });
  await tables.press("Enter");
  assert((await info.innerText()).includes(name));
  assert((await info.innerText()).includes(range));
  assert((await info.innerText()).includes(formula));
  assert(await button("Download data-only copy").isDisabled());
  const [original] = await Promise.all([
    p.waitForEvent("download"),
    button("Download original").click(),
  ]);
  assert.deepEqual(await readFile(await original.path()), bytes);
  await button("Close").press("Enter");
  p.once("dialog", (d) => d.accept());
  await action("Close workbook");
  if (source !== "Sales workbook") await action("Switch to " + source);
  await p.getByRole("main", { name: source, exact: true }).waitFor();
}

/** Review the existing calculated sales column and check occupied totals.
 * Exercise an append, a failed input, two undos and redo on the second sheet. */
export async function exerciseSalesTables(p: Page) {
  const { button, data, cell, pane, field, create } = controls(p);
  await cell("C2").click();
  await data("Create table");
  assert.equal(await field("Table range").inputValue(), "A1:E9");
  assert(await field("Calculate last column").isChecked());
  assert.equal(await field("Left factor").inputValue(), "Units");
  assert.equal(await field("Right factor").inputValue(), "Unit price");
  await field("Table name").fill("A1");
  await button("Review table").click();
  await pane.getByRole("alert").waitFor();
  await field("Table name").fill("Orders");
  await create();
  await pane.getByText(/A10 is occupied/).waitFor();
  assert.equal(await cell("E10").innerText(), "$99.00");
  await button("Select table").click();
  assert.equal(await p.locator('td[aria-selected="true"]').count(), 45);
  await button("Close tables").click();
  await checkStrictTable(
    p,
    "Orders",
    "Sales!A1:E9",
    "Amount = Units × Unit price",
  );
  await button("Undo").click();
  await data("Tables");
  await pane.getByText(/No tables/).waitFor();
  await button("Close tables").click();
  await button("Inventory").click();
  await data("Create table");
  assert.equal(await field("Table range").inputValue(), "A1:C5");
  await field("Table name").fill("InventoryData");
  await create();
  await field("Product").fill("Jam");
  await field("Stock").fill("twelve");
  await field("Reserved").fill("2");
  await cell("C4").click();
  assert(await button("Append record").isDisabled());
  await button("Keep input").click();
  assert(
    await field("Product").evaluate((el) => el === document.activeElement),
    "Keep input should restore field focus",
  );
  assert.equal(await field("Stock").inputValue(), "twelve");
  await button("Append record").click();
  assert.match(await pane.getByRole("alert").innerText(), /number/);
  assert.equal(await cell("A6").innerText(), "");
  await field("Stock").fill("12");
  await button("Append record").click();
  assert.equal(await cell("A6").innerText(), "Jam");
  assert.equal(await cell("B6").innerText(), "12");
  assert.equal(await cell("D6").innerText(), "");
  await pane.getByText(/A1:C6/).first().waitFor();
  await button("Undo").click();
  assert.equal(await cell("A6").innerText(), "");
  await button("Redo").click();
  assert.equal(await cell("C6").innerText(), "2");
  await button("Undo").click();
  await button("Undo").click();
  await pane.getByText(/No tables/).waitFor();
  await button("Close tables").press("Escape");
  assert.equal(await pane.count(), 0);
  await button("Sales").click();
}

export async function exerciseBlankTables(p: Page) {
  const { button, data, cell, pane, field, create } = controls(p);
  await cell("B13").click();
  await cell("B13").evaluate((td) => {
    const data = new DataTransfer();
    data.setData(
      "text/plain",
      "Product\tUnits\tPrice\tAmount\nTea\t2\t4.5\t\nCoffee\t1\t6\t",
    );
    td.dispatchEvent(
      new ClipboardEvent("paste", {
        bubbles: true,
        cancelable: true,
        clipboardData: data,
      }),
    );
  });
  await button("Confirm paste").click();
  assert.equal(await cell("D14").innerText(), "4.5");
  await data("Create table");
  await field("Table range").fill("B13:E15");
  await field("Table name").fill("Products");
  await field("Calculate last column").check();
  await field("Left factor").selectOption("Units");
  await field("Right factor").selectOption("Price");
  await create();
  assert.equal(await cell("E14").innerText(), "9");
  assert.equal(await cell("E15").innerText(), "6");
  await field("Product").fill("Cocoa");
  await field("Units").fill("4");
  await field("Price").fill("3.5");
  await button("Append record").click();
  assert.equal(await cell("E16").innerText(), "14");
  await pane
    .getByText(/B13:E16/)
    .first()
    .waitFor();
  await cell("C16").click();
  await p.keyboard.type("5");
  await p.keyboard.press("Enter");
  assert.equal(await cell("E16").innerText(), "17.5");
  await button("Close tables").click();
  const download = p.waitForEvent("download");
  for (const name of ["File", "Download XLSX"])
    await p.getByRole("menuitem", { name, exact: true }).click();
  const file = await download;
  // Check the actual downloaded bytes. Only this test's own fixture is trusted.
  const { workbook, blocked } = await decodeXlsx(
    await readFile(await file.path()),
  );
  const table = workbook.tables?.[0];
  assert.equal(table?.name, "Products");
  assert.deepEqual(
    [table.row, table.column, table.rows, table.columns],
    [12, 1, 4, 4],
  );
  assert.deepEqual(table.product, {
    field: "Amount",
    left: "Units",
    right: "Price",
  });
  assert(blocked.some((issue) => issue.includes("original package")));
  const calc = createCalculation(createWorkbookEditor(workbook));
  try {
    assert.equal(
      calc.read({ sheetId: table.sheetId, row: 15, column: 4 }),
      17.5,
    );
  } finally {
    calc.dispose();
  }
  if (process.env.DATTUM_OUTPUT)
    await file.saveAs(process.env.DATTUM_OUTPUT + "/products.xlsx");
  await checkStrictTable(
    p,
    "Products",
    "'Sheet 1'!B13:E16",
    "Amount = Units × Price",
  );
  for (let i = 0; i < 4; i++) await button("Undo").click();
  assert.equal(await cell("B13").innerText(), "");
  assert.equal(await cell("E16").innerText(), "");
  await exerciseTableHeaders(p);
  await exerciseTableTypes(p);
}

export async function exerciseTableHeaders(p: Page) {
  const { button, cell, field, data, create } = controls(p);
  await cell("A18").click();
  await cell("A18").evaluate((td) => {
    const clip = new DataTransfer();
    clip.setData(
      "text/plain",
      "Unit price\tUnit  price\tQty\tAmount\n2\t100\t5\t",
    );
    td.dispatchEvent(
      new ClipboardEvent("paste", {
        bubbles: true,
        cancelable: true,
        clipboardData: clip,
      }),
    );
  });
  await button("Confirm paste").click();
  await data("Create table");
  await field("Table range").fill("A18:D19");
  await field("Table name").fill("Factors");
  await field("Calculate last column").check();
  await field("Left factor").selectOption({ index: 1 });
  await field("Right factor").selectOption("Qty");
  await create();
  assert.equal(
    await cell("D19").innerText(),
    "500",
    "The second price column must remain distinct",
  );
  assert.equal(await field("B · Unit price").count(), 1);
  await button("Close tables").click();
  await checkStrictTable(
    p,
    "Factors",
    "'Sheet 1'!A18:D19",
    "D · Amount = B · Unit  price × C · Qty",
  );
  await button("Undo").click();
  await button("Undo").click();
}
export async function exerciseTableTypes(p: Page) {
  const { button, cell, field, data, create } = controls(p);
  await cell("A18").click();
  await cell("A18").evaluate((td) => {
    const clip = new DataTransfer();
    clip.setData("text/plain", "Code\tQty\nTea\t5");
    td.dispatchEvent(
      new ClipboardEvent("paste", {
        bubbles: true,
        cancelable: true,
        clipboardData: clip,
      }),
    );
  });
  await button("Confirm paste").click();
  await data("Create table");
  await field("Table range").fill("A18:B19");
  await create();
  await field("Code").fill("2e2");
  await field("Qty").fill("6");
  await cell("A19").dblclick();
  await cell("A19").locator("textarea").fill("");
  await p.keyboard.press("Enter");
  await cell("A19").click();
  await p.keyboard.type("9");
  await p.keyboard.press("Enter");
  assert.equal(
    await button("Keep input").count(),
    0,
    "The changed field type must expire the draft",
  );
  await button("Discard input").click();
  assert(await field("Code").evaluate((e) => e === document.activeElement));
  await button("Close tables").click();
  for (let i = 0; i < 4; i++) await button("Undo").click();
}

import assert from "node:assert/strict";
import type { Page } from "playwright";

function controls(p: Page) {
  const cell = (at: string) =>
    p.locator(
      'td[data-column="' +
        (at.charCodeAt(0) - 65) +
        '"][data-row="' +
        (Number(at.slice(1)) - 1) +
        '"]',
    );
  const toolbar = p.getByRole("toolbar", { name: "Home" });
  const tool = (name: string) =>
    toolbar.getByRole("button", { name, exact: true });
  const menu = (name: string) => p.getByRole("menuitem", { name, exact: true });
  return { cell, tool, menu, bar: p.getByLabel("Cell value", { exact: true }) };
}

/** Add the quantities below Sales, then inspect the sources without copying them. */
export async function exerciseSalesSum(p: Page) {
  const { cell, tool, menu, bar } = controls(p);
  await cell("C10").click();
  await tool("AutoSum").click();
  assert.equal(await bar.inputValue(), "=SUM(C2:C9)");
  assert.equal(await cell("C10").innerText(), "22");
  await menu("Formulas").click();
  await p
    .getByRole("menuitemcheckbox", { name: "Show Formulas", exact: true })
    .click();
  assert.equal(
    await tool("Show Formulas").getAttribute("aria-pressed"),
    "true",
  );
  assert.equal(await cell("E10").innerText(), "=SUM(E2:E9)");
  assert.equal(await cell("E2").innerText(), "=C2*D2");
  const text = await cell("C10").evaluate((el) => {
    const data = new DataTransfer();
    el.dispatchEvent(
      new ClipboardEvent("copy", {
        bubbles: true,
        cancelable: true,
        clipboardData: data,
      }),
    );
    return data.getData("text/plain");
  });
  assert.equal(text, "22");
  await tool("Show Formulas").press("Space");
  assert.equal(await cell("E10").innerText(), "$99.00");
  await tool("Undo").click();
  assert.equal(await cell("C10").innerText(), "");
  // The download covers the entire workbook. Point back to Sales even
  // when the user has since selected another sheet with the same address.
  await cell("B2").click();
  await p.keyboard.type("=IF(C2,1,0)");
  await p.keyboard.press("Enter");
  await p.getByRole("button", { name: "Inventory", exact: true }).click();
  assert.equal(await cell("B2").innerText(), "24");
  await menu("File").click();
  await menu("Download XLSX").click();
  await p
    .getByText(/Cannot safely export cell B2 on .*Sales.*formula.*SUM/i)
    .waitFor();
  await p.getByRole("button", { name: "Sales", exact: true }).click();
  await tool("Undo").click();
  assert.equal(await cell("B2").innerText(), "Tea");
}

/** Start with 2 and 3 in A1:A2, check source and recover from an export rejection. */
export async function exerciseBlankSum(p: Page) {
  const { cell, tool, menu, bar } = controls(p);
  const edit = async (at: string, text: string) => {
    await cell(at).click();
    await p.keyboard.type(text);
    await p.keyboard.press("Enter");
  };
  await cell("A1").click();
  await p.keyboard.press("Shift+ArrowDown");
  await tool("AutoSum").press("Enter");
  assert.equal(await cell("A3").innerText(), "5");
  assert.equal(await bar.inputValue(), "=SUM(A1:A2)");
  await edit("A2", "4");
  assert.equal(await cell("A3").innerText(), "6");
  await cell("A3").click();
  await tool("Currency").click();
  assert.equal(await cell("A3").innerText(), "$6.00");
  await tool("Undo").click();
  assert.equal(await cell("A3").innerText(), "6");
  await tool("AutoSum").click();
  await p.getByText(/Choose an empty output cell/).waitFor();
  assert.equal(await cell("A3").innerText(), "6");
  await edit("B1", "=IF(A1,1,0)");
  assert.equal(await cell("B1").innerText(), "1");
  const download = async () => {
    await menu("File").click();
    await menu("Download XLSX").click();
  };
  await download();
  await p.getByText(/Cannot safely export cell B1/).waitFor();
  await tool("Undo").click();
  await edit("B1", "=SUM($A$2:A1)");
  assert.equal(await cell("B1").innerText(), "6");
  const result = p.waitForEvent("download");
  await download();
  const file = await result;
  if (process.env.DATTAM_OUTPUT)
    await file.saveAs(process.env.DATTAM_OUTPUT + "/sum.xlsx");
  assert.equal(await file.failure(), null);
  await tool("Undo").click();
  await tool("Undo").click();
  assert.equal(await cell("A3").innerText(), "5");
  await tool("Undo").click();
  assert.equal(await cell("A3").innerText(), "");
}

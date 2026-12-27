import { readFile } from "node:fs/promises";
import assert from "node:assert/strict";
import type { Page } from "playwright";
import { decodeXlsx } from "../../packages/xlsx/src/import.js";
import { readStoredCell } from "@dattum/core";
import { fileAction } from "./starter-scenario.js";

function controls(p: Page) {
  const cell = (at: string) =>
    p.locator(
      'td[data-column="' +
        (at.charCodeAt(0) - 65) +
        '"][data-row="' +
        (Number(at.slice(1)) - 1) +
        '"]',
    );
  const action = (name: string) =>
    p.getByRole("toolbar").getByRole("button", { name, exact: true });
  const menu = (name: string) => p.getByRole("menuitem", { name, exact: true });
  const label = p.getByRole("textbox", { name: "Name box", exact: true });
  const select = async (a: string, b: string) => {
    await cell(a).click();
    await cell(b).click({ modifiers: ["Shift"] });
  };
  return { cell, action, menu, label, select };
}

/** Protect stored data and recalculate Sales totals after an atomic clear and undo. */
export async function exerciseSalesCells(p: Page) {
  const { cell, action, menu, select } = controls(p);
  await select("B2", "A2");
  await action("Merge cells").click();
  const dialog = p.getByRole("dialog", { name: "Merge A2:B2?" });
  await dialog.getByRole("button", { name: "Cancel" }).click();
  await dialog.waitFor({ state: "detached" });
  assert.equal(await cell("A2").innerText(), "East");
  assert.equal(await cell("B2").innerText(), "Tea");
  await select("C2", "E2");
  await p.keyboard.press("Delete");
  for (const at of ["C2", "D2", "E2"])
    assert.equal(await cell(at).innerText(), "");
  assert.equal(await cell("E10").innerText(), "$81.00");
  await action("Undo").click();
  assert.equal(await cell("E10").innerText(), "$90.00");
  await cell("E2").click();
  await p.keyboard.press("Shift+F10");
  await menu("Clear contents").click();
  assert.equal(await cell("C2").innerText(), "2");
  assert.equal(await cell("E2").innerText(), "");
  await action("Undo").click();
  await cell("B2").dblclick();
  const input = cell("B2").locator("textarea");
  await input.press("Home");
  await input.press("Delete");
  assert.equal(await input.inputValue(), "ea");
  await input.press("Escape");
  assert.equal(await cell("B2").innerText(), "Tea");
  await select("B13", "A12");
  await menu("Edit").click();
  await menu("Merge cells").click();
  assert.equal(await cell("A12").getAttribute("colspan"), "2");
  assert.equal(await cell("A12").getAttribute("rowspan"), "2");
  await cell("A12").dblclick();
  await p.keyboard.type("Sample");
  await p.keyboard.press("Enter");
  assert.equal(await cell("A12").innerText(), "Sample");
  await cell("A12").click();
  await action("Unmerge cells").click();
  assert(await cell("B13").isVisible());
  for (let i = 0; i < 3; i++) await action("Undo").click();
  assert.equal(await cell("A12").innerText(), "");
  assert.equal(await cell("E2").innerText(), "$9.00");
  await cell("A1").click();
}

/** Download the visible merge, including its editable formula, then reset this workbook. */
export async function exerciseBlankCells(p: Page, blank: string) {
  const { cell, action, menu, label, select } = controls(p);
  async function enter(at: string, text: string) {
    await cell(at).click();
    await p.keyboard.type(text);
    await p.keyboard.press("Enter");
  }
  await enter("A1", "2");
  await enter("B2", "=A1*3");
  await select("D3", "B2");
  await action("Merge cells").click();
  assert.equal(await label.inputValue(), "B2:D3");
  assert.equal(await cell("B2").innerText(), "6");
  assert.equal(await cell("B2").getAttribute("colspan"), "3");
  assert(!(await cell("C2").isVisible()));
  await cell("B2").dblclick();
  const draft = cell("B2").locator("textarea");
  assert.equal(await draft.inputValue(), "=A1*3");
  await draft.press("End");
  await draft.press("Backspace");
  await draft.press("4");
  await draft.press("Enter");
  assert.equal(await cell("B2").innerText(), "8");
  await fileAction(p, "Switch to Sales workbook");
  await fileAction(p, "Switch to " + blank);
  assert.equal(await cell("B2").getAttribute("colspan"), "3");
  const download = p.waitForEvent("download");
  await fileAction(p, "Download XLSX");
  const file = await download;
  const { workbook } = await decodeXlsx(await readFile(await file.path()));
  const value = readStoredCell(workbook.sheets[0], { row: 1, column: 1 });
  assert.deepEqual(value, { formula: "A1*4" });
  if (process.env.DATTUM_OUTPUT)
    await file.saveAs(process.env.DATTUM_OUTPUT + "/merged.xlsx");
  await cell("B2").click();
  await menu("Edit").click();
  await menu("Clear contents").click();
  assert.equal(await cell("B2").innerText(), "");
  assert.equal(await cell("B2").getAttribute("colspan"), "3");
  await action("Undo").click();
  assert.equal(await cell("B2").innerText(), "8");
  await menu("Edit").click();
  await menu("Unmerge cells").click();
  assert(await cell("D3").isVisible());
  await action("Undo").click();
  assert(!(await cell("D3").isVisible()));
  for (let i = 0; i < 4; i++) await action("Undo").click();
  assert.equal(await cell("B2").innerText(), "");
  assert.equal(await cell("A1").innerText(), "");
  await cell("A1").click();
}

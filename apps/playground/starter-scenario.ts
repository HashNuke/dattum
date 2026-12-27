import { exerciseSalesDelete, exerciseBlankDelete } from "./delete-scenario.js";
import { exerciseSalesInsert, exerciseBlankInsert } from "./insert-scenario.js";
import { exerciseSalesCells, exerciseBlankCells } from "./cell-scenario.js";
import { exerciseSalesRows, exerciseBlankRows } from "./row-scenario.js";
import { exerciseSalesPivot, exerciseBlankPivot } from "./pivot-scenario.js";
import { exerciseSalesTables, exerciseBlankTables } from "./table-scenario.js";
import { exerciseSalesList, exerciseBlankList } from "./list-scenario.js";
import {
  exerciseSalesTrace,
  exerciseBlankTrace,
  exerciseOperators,
} from "./trace-scenario.js";
import { exerciseHighlights } from "./highlight-scenario.js";
import { exerciseSalesSum } from "./sum-scenario.js";
import { exerciseFormulaEntry } from "./formula-entry-scenario.js";
import { exerciseNumbers } from "./number-scenario.js";
import { exerciseFonts } from "./font-scenario.js";
import assert from "node:assert/strict";
import type { Page } from "playwright";

export async function fileAction(p: Page, name: string) {
  const item = (label: string) =>
    p.getByRole("menuitem", { name: label, exact: true });
  await item("File").click();
  await item(name).click();
}

/** Exercise the first playground's sample, then leave a fresh workbook for the clipboard checks. */
export async function exerciseStarter(p: Page) {
  const cell = (at: string) =>
    p.locator(
      'td[data-column="' +
        (at.charCodeAt(0) - 65) +
        '"][data-row="' +
        (Number(at.slice(1)) - 1) +
        '"]',
    );
  const sheet = (name: string) =>
    p
      .getByRole("navigation", { name: "Worksheets" })
      .getByRole("button", { name, exact: true });
  const toolbar = p.getByRole("toolbar", { name: "Home" });
  const value = p.getByLabel("Cell value", { exact: true });
  const home = () => fileAction(p, "All playgrounds");
  const back = () =>
    p.getByRole("link", { name: "Spreadsheet", exact: true }).click();
  assert.equal(await cell("A1").innerText(), "Region");
  assert.equal(await cell("E10").innerText(), "$90.00");
  assert.equal(
    await toolbar
      .getByRole("button", { name: "Undo", exact: true })
      .getAttribute("aria-disabled"),
    "true",
  );
  await cell("A1").dblclick();
  const inside = cell("A1").locator("textarea");
  assert(
    await inside.evaluate(
      (e) => getComputedStyle(e).color !== getComputedStyle(e).backgroundColor,
    ),
    "Header text must be visible while typing",
  );
  await inside.press("Escape");
  await exerciseOperators(p);
  await exerciseSalesDelete(p);
  await exerciseSalesInsert(p);
  await exerciseSalesCells(p);
  await exerciseSalesPivot(p);
  await exerciseSalesRows(p);
  await cell("C2").click();
  await p.keyboard.press("F2");
  await p.keyboard.type("9");
  const fileMenu = p.getByRole("menuitem", { name: "File", exact: true });
  async function keyboardFile() {
    await p.keyboard.press("F10");
    assert(
      await fileMenu.evaluate((e) => document.activeElement === e),
      "F10 must reach File",
    );
    await p.keyboard.press("ArrowDown");
    assert.equal(
      await p
        .getByRole("menuitem", { name: "New blank workbook", exact: true })
        .getAttribute("aria-disabled"),
      "true",
    );
    assert.equal(
      await p
        .getByRole("menuitem", { name: "All playgrounds", exact: true })
        .getAttribute("aria-disabled"),
      "false",
    );
    await p.keyboard.press("Escape");
    await p.keyboard.press("Escape");
  }
  await keyboardFile();
  assert.equal(await cell("C2").locator("textarea:focus").count(), 1);
  await p.keyboard.type("8");
  assert.equal(await value.inputValue(), "298");
  await value.click();
  await p.keyboard.press("Home");
  await p.keyboard.type("3");
  await keyboardFile();
  await p.keyboard.type("1");
  assert.equal(await value.inputValue(), "31298", "Keep the value bar caret");
  assert(await value.evaluate((e) => e === document.activeElement));
  await p.keyboard.press("Escape");
  await p.keyboard.type("4");
  assert(await sheet("Inventory").isDisabled());
  await home();
  await back();
  assert.equal(await value.inputValue(), "4");
  assert(await p.locator("textarea:focus").count());
  await keyboardFile();
  assert(await p.locator("textarea:focus").count());
  await p.keyboard.press("Enter");
  assert.equal(await cell("E2").innerText(), "$18.00");
  assert.equal(await cell("E10").innerText(), "$99.00");
  await exerciseSalesSum(p);
  await exerciseHighlights(p);
  await exerciseSalesTrace(p);
  await exerciseSalesList(p);
  await exerciseSalesTables(p);
  await exerciseFonts(p);
  await exerciseNumbers(p);
  await cell("E2").click();
  assert.equal(await value.inputValue(), "=C2*D2");
  await sheet("Inventory").click();
  assert.equal(await cell("D2").innerText(), "20");
  await cell("C2").click();
  await p.keyboard.type("7");
  await p.keyboard.press("Enter");
  assert.equal(await cell("D2").innerText(), "17");
  await sheet("Sales").click();
  assert.equal(await value.inputValue(), "=C2*D2");
  const visible = async (at: string) => {
    assert(
      await cell(at).evaluate((td) => {
        const area = td.closest(".dattum-viewport")!;
        const box = area.getBoundingClientRect();
        const corner = area.querySelector("thead th")!.getBoundingClientRect();
        const c = td.getBoundingClientRect();
        return (
          td.tabIndex === 0 &&
          c.left >= corner.right - 1 &&
          c.top >= corner.bottom - 1 &&
          c.right <= box.right + 1 &&
          c.bottom <= box.bottom + 1
        );
      }),
      at + " should be visible after changing sheets or returning",
    );
  };
  await cell("T65").click();
  await cell("T65").evaluate((td) => {
    const data = new DataTransfer();
    data.setData("text/plain", "pending");
    td.dispatchEvent(
      new ClipboardEvent("paste", {
        clipboardData: data,
        bubbles: true,
        cancelable: true,
      }),
    );
  });
  assert(await sheet("Inventory").isDisabled());
  await keyboardFile();
  await home();
  await back();
  assert(await sheet("Inventory").isDisabled());
  await p.getByRole("button", { name: "Cancel", exact: true }).click();
  assert.equal(await cell("T65").innerText(), "");
  await sheet("Inventory").click();
  await visible("C3");
  await sheet("Sales").click();
  await visible("T65");
  await home();
  await back();
  await visible("T65");
  const download = p.waitForEvent("download");
  await fileAction(p, "Download XLSX");
  const file = await download;
  if (process.env.DATTUM_OUTPUT)
    await file.saveAs(process.env.DATTUM_OUTPUT + "/starter.xlsx");
  await fileAction(p, "New blank workbook");
  assert.equal(await cell("A1").innerText(), "");
  // Verify the table download before formula entry leaves a multiline
  // expression in B4, outside the subset supported by the XLSX writer.
  // The earlier imported table consumed a document ID. Carry this exact
  // name through the switch checks so a different open book cannot match.
  const blank = await p.getByRole("main").getAttribute("aria-label");
  assert(blank && /^Book [1-9]\d*$/.test(blank));
  await exerciseBlankDelete(p, blank);
  await exerciseBlankInsert(p, blank);
  await exerciseBlankCells(p, blank);
  await exerciseBlankTables(p);
  await exerciseBlankPivot(p);
  await exerciseBlankRows(p);
  await exerciseFormulaEntry(p);
  await exerciseBlankTrace(p);
  await exerciseBlankList(p);
  await cell("A1").click();
  await p.keyboard.type("List");
  await p.keyboard.press("Enter");
  await fileAction(p, "Switch to Sales workbook");
  assert.equal(await cell("E10").innerText(), "$99.00");
  await fileAction(p, "Switch to " + blank);
  assert.equal(await p.locator("td:focus").count(), 1);
  assert.equal(await cell("A1").innerText(), "List");
  p.once("dialog", (dialog) => dialog.dismiss());
  await fileAction(p, "Close workbook");
  assert.equal(await cell("A1").innerText(), "List");
  p.once("dialog", (dialog) => dialog.accept());
  await fileAction(p, "Close workbook");
  assert.equal(await cell("E2").innerText(), "$18.00");
  await fileAction(p, "New blank workbook");
}

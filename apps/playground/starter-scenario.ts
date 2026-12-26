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
  const books = p.getByRole("combobox", { name: "Workbook", exact: true });
  const toolbar = p.getByRole("toolbar", { name: "Home" });
  const value = p.getByLabel("Cell value", { exact: true });
  const home = () => p.getByRole("link", { name: "All playgrounds" }).click();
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
  await cell("C2").click();
  await p.keyboard.type("4");
  assert(await sheet("Inventory").isDisabled());
  await home();
  await back();
  assert.equal(await value.inputValue(), "4");
  await value.press("Enter");
  assert.equal(await cell("E2").innerText(), "$18.00");
  assert.equal(await cell("E10").innerText(), "$99.00");
  await exerciseSalesSum(p);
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
        const area = td.closest(".dattam-viewport")!;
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
  if (process.env.DATTAM_OUTPUT)
    await file.saveAs(process.env.DATTAM_OUTPUT + "/starter.xlsx");
  await fileAction(p, "New blank workbook");
  assert.equal(await cell("A1").innerText(), "");
  await exerciseFormulaEntry(p);
  await cell("A1").click();
  await p.keyboard.type("List");
  await p.keyboard.press("Enter");
  await books.selectOption({ label: "Sales workbook" });
  assert.equal(await cell("E10").innerText(), "$99.00");
  await books.selectOption({ label: "Book 1" });
  assert.equal(await cell("A1").innerText(), "List");
  p.once("dialog", (dialog) => dialog.dismiss());
  await fileAction(p, "Close workbook");
  assert.equal(await cell("A1").innerText(), "List");
  p.once("dialog", (dialog) => dialog.accept());
  await fileAction(p, "Close workbook");
  assert.equal(await cell("E2").innerText(), "$18.00");
  await fileAction(p, "New blank workbook");
}

import { readFile } from "node:fs/promises";
import assert from "node:assert/strict";
import type { Page } from "playwright";
import { decodeXlsx } from "../../packages/xlsx/src/import.js";
import { readStoredCell } from "@dattum/core";
import { fileAction } from "./starter-scenario.js";
import { controls } from "./line-controls.js";

async function ask(p: Page, target: string) {
  const dialog = p.getByRole("dialog", {
    name: "Delete " + target + "?",
    exact: true,
  });
  await dialog.waitFor();
  const cancel = dialog.getByRole("button", { name: "Cancel", exact: true });
  assert(await cancel.evaluate((el) => el === document.activeElement));
  assert(
    await dialog.evaluate((el) => {
      const r = el.getBoundingClientRect();
      const title = el.querySelector("h2")!.getBoundingClientRect();
      const action = el.querySelector("button")!.getBoundingClientRect();
      const description = el.querySelector("div")!;
      return (
        title.top >= r.top &&
        action.bottom <= r.bottom &&
        description.scrollTop === 0 &&
        el.scrollTop === 0 &&
        r.left >= 0 &&
        r.right <= innerWidth &&
        r.top >= 0 &&
        r.bottom <= innerHeight + 1 &&
        el.scrollWidth === el.clientWidth
      );
    }),
  );
  return {
    dialog,
    accept: async () => {
      await dialog.getByRole("button", { name: "Delete", exact: true }).click();
      await dialog.waitFor({ state: "detached" });
    },
  };
}

/** A row deletion moves owners. A column deletion can invalidate their targets. */
export async function exerciseSalesDelete(p: Page) {
  const { cell, column, action, menu, formula } = controls(p);
  await cell("C2").click();
  await menu("Edit").click();
  await menu("Delete rows").click();
  for (const native of [true, false]) {
    const { dialog } = await ask(p, "row 2");
    assert.equal(await dialog.getByRole("checkbox").count(), 0);
    if (native) await dialog.evaluate((el: HTMLDialogElement) => el.close());
    else
      await dialog.getByRole("button", { name: "Close", exact: true }).click();
    await dialog.waitFor({ state: "detached" });
    assert.equal(await cell("B2").innerText(), "Tea");
    assert(await cell("C2").evaluate((el) => document.activeElement === el));
    await menu("Edit").click();
    await menu("Delete rows").click();
  }
  const first = await ask(p, "row 2");
  const text = await first.dialog.innerText();
  assert.match(text, /7 populated cells/);
  assert.match(text, /6 outside/);
  assert.match(text, /Sales/);
  await p.keyboard.press("Enter");
  await first.dialog.waitFor({ state: "detached" });
  assert.equal(await cell("B2").innerText(), "Tea");
  await p.keyboard.press("Shift+F10");
  await menu("Delete rows").click();
  await (await ask(p, "row 2")).accept();
  assert.equal(await cell("B2").innerText(), "Coffee");
  assert.equal(await cell("E9").innerText(), "$81.00");
  await formula("E9", "SUM(E2:E8)");
  await action("Undo").click();
  assert.equal(await cell("E10").innerText(), "$90.00");
  await action("Redo").click();
  assert.equal(await cell("E9").innerText(), "$81.00");
  await action("Undo").click();
  const previous = p.viewportSize()!;
  await p.setViewportSize({
    width: previous.width === 375 ? 375 : 568,
    height: 320,
  });
  await column("C").click({ button: "right" });
  await menu("Delete columns").click();
  const blocked = await ask(p, "column C");
  assert.match(await blocked.dialog.innerText(), /8 formulas.*#REF!/);
  assert.match(await blocked.dialog.innerText(), /XLSX/i);
  await p.keyboard.press("Escape");
  await blocked.dialog.waitFor({ state: "detached" });
  await p.setViewportSize(previous);
  assert.equal(await cell("C2").innerText(), "2");
  await menu("Edit").click();
  await menu("Delete columns").click();
  await (await ask(p, "column C")).accept();
  assert.equal(await cell("D2").innerText(), "#REF!");
  await fileAction(p, "Download XLSX");
  await p.getByText(/Cannot safely export cell D2/).waitFor();
  await action("Undo").click();
  const download = p.waitForEvent("download");
  await fileAction(p, "Download XLSX");
  assert.equal(await (await download).failure(), null);
  await cell("A12").click();
  await cell("B13").click({ modifiers: ["Shift"] });
  await action("Merge cells").click();
  await cell("C13").click();
  await menu("Edit").click();
  await menu("Delete rows").click();
  await p.getByText(/Deletion splits a merge/).waitFor();
  assert.equal(await p.getByRole("dialog").count(), 0);
  await action("Undo").click();
  assert.equal(await cell("E10").innerText(), "$90.00");
  await cell("A1").click();
}

/** Remove two rows then two columns from the independent Calc example. */
export async function exerciseBlankDelete(p: Page, blank: string) {
  const { cell, row, column, enter, formula, action, menu } = controls(p);
  // Moving an empty style or merge is a real layout edit.
  await cell("C2").click();
  await action("Bold").click();
  await cell("C4").click();
  await cell("D4").click({ modifiers: ["Shift"] });
  await action("Merge cells").click();
  await cell("A1").click();
  await menu("Edit").click();
  await menu("Delete columns").click();
  const metadata = await ask(p, "column A");
  const description = await metadata.dialog.innerText();
  assert.match(description, /1 format range moved/);
  assert.match(description, /1 merge or column width moved/);
  await metadata.accept();
  assert.equal(
    await cell("B2").evaluate((el) => getComputedStyle(el).fontWeight),
    "700",
  );
  assert.equal(await cell("B4").getAttribute("colspan"), "2");
  for (let i = 0; i < 3; i++) await action("Undo").click();
  for (const [at, value] of [
    ["A1", "100"],
    ["B3", "20"],
    ["C1", "2"],
    ["C2", "7"],
    ["C3", "11"],
    ["C4", "3"],
    ["C5", "4"],
    ["D1", "=$C1+C$4+$C$5"],
    ["D4", "=SUM(C1:C5)"],
  ])
    await enter(at, value);
  await row(3).click();
  await row(2).click({ modifiers: ["Shift"] });
  await row(2).click({ button: "right" });
  await menu("Delete rows").click();
  await (await ask(p, "rows 2–3")).accept();
  await formula("D1", "$C1+C$2+$C$3");
  await formula("D2", "SUM(C1:C3)");
  await column("A").click();
  await column("B").click({ modifiers: ["Shift"] });
  await menu("Edit").click();
  await menu("Delete columns").click();
  await (await ask(p, "columns A–B")).accept();
  await formula("B1", "$A1+A$2+$A$3");
  await formula("B2", "SUM(A1:A3)");
  assert.equal(await cell("B2").innerText(), "9");
  await enter("A2", "5");
  await fileAction(p, "Switch to Sales workbook");
  await fileAction(p, "Switch to " + blank);
  assert.equal(await cell("B1").innerText(), "11");
  assert.equal(await cell("B2").innerText(), "11");
  const download = p.waitForEvent("download");
  await fileAction(p, "Download XLSX");
  const file = await download;
  const { workbook } = await decodeXlsx(await readFile(await file.path()));
  const source = (row: number) =>
    readStoredCell(workbook.sheets[0], { row, column: 1 });
  assert.deepEqual(source(0), { formula: "$A1+A$2+$A$3" });
  assert.deepEqual(source(1), { formula: "SUM(A1:A3)" });
  if (process.env.DATTAM_OUTPUT)
    await file.saveAs(process.env.DATTAM_OUTPUT + "/delete.xlsx");
  for (let i = 0; i < 12; i++) await action("Undo").click();
  assert.equal(await cell("A1").innerText(), "");
  assert.equal(await cell("D4").innerText(), "");
  await cell("A1").click();
}

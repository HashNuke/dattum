import { readFile } from "node:fs/promises";
import assert from "node:assert/strict";
import type { Page } from "playwright";
import { decodeXlsx } from "../../packages/xlsx/src/import.js";
import { readStoredCell } from "@dattam/core";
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
  const row = (n: number) =>
    p.getByRole("rowheader", { name: String(n), exact: true });
  const column = (name: string) =>
    p.getByRole("columnheader", { name, exact: true });
  const label = p.locator(".dattam-value-bar strong");
  const menu = (name: string) => p.getByRole("menuitem", { name, exact: true });
  const action = (name: string) =>
    p.getByRole("toolbar").getByRole("button", { name, exact: true });
  async function enter(at: string, text: string) {
    await cell(at).click();
    await p.keyboard.type(text);
    await p.keyboard.press("Enter");
  }
  async function formula(at: string, source: string) {
    await cell(at).click();
    assert.equal(
      await p.getByLabel("Cell value", { exact: true }).inputValue(),
      "=" + source,
    );
  }
  return { cell, row, column, label, menu, action, enter, formula };
}

/** Insert into the Sales series. Preserve formatting and protect an unrelated merge. */
export async function exerciseSalesInsert(p: Page) {
  const { cell, row, column, label, menu, action, enter, formula } =
    controls(p);
  await cell("C3").click();
  await menu("Insert").click();
  await menu("Insert rows above").click();
  assert.equal(await label.innerText(), "C3");
  assert.equal(await cell("C3").innerText(), "");
  assert.equal(await cell("E11").innerText(), "$90.00");
  await formula("E11", "SUM(E2:E10)");
  await formula("G4", "E4+E4*F4");
  await enter("E3", "7");
  assert.equal(await cell("E11").innerText(), "$97.00");
  await enter("F3", "10");
  assert.equal(await cell("F3").innerText(), "10.0%");
  for (let i = 0; i < 3; i++) await action("Undo").click();
  assert.equal(await cell("E10").innerText(), "$90.00");
  await action("Redo").click();
  assert.equal(await cell("E11").innerText(), "$90.00");
  await action("Undo").click();
  await cell("A12").click();
  await cell("B13").click({ modifiers: ["Shift"] });
  await action("Merge cells").click();
  await cell("C13").click();
  await p.keyboard.press("Shift+F10");
  await menu("Insert rows above").click();
  await p.getByText("Insertion splits a merge", { exact: true }).waitFor();
  assert.equal(await cell("A12").getAttribute("rowspan"), "2");
  await action("Undo").click();
  assert(await cell("B13").isVisible());
  // An unselected heading chooses that line. A second right click within a
  // larger selection in the blank example below must preserve the selection.
  await row(2).click({ button: "right" });
  assert.equal(
    await menu("Insert columns left").getAttribute("aria-disabled"),
    "true",
  );
  await menu("Insert rows below").click();
  assert.equal(await label.innerText(), "3:3");
  assert.equal(await cell("B3").innerText(), "");
  await action("Undo").click();
  const handle = column("C").getByRole("separator");
  await handle.press("ArrowRight");
  const width = await cell("C2").evaluate(
    (el) => el.getBoundingClientRect().width,
  );
  await column("B").click({ button: "right" });
  assert.equal(
    await menu("Insert rows below").getAttribute("aria-disabled"),
    "true",
  );
  await menu("Insert columns right").click();
  assert.equal(await label.innerText(), "C:C");
  assert.equal(await cell("D2").innerText(), "2");
  assert.equal(
    await cell("C2").evaluate((el) => el.getBoundingClientRect().width),
    width,
  );
  await action("Undo").click();
  await handle.press("Home");
  await cell("A1").click();
}

/** A heading can be partially visible. Reveal the inserted line on that axis only. */
async function insertAtEdge(p: Page, axis: "column" | "row") {
  const horizontal = axis === "column";
  const viewport = p.locator(".dattam-viewport");
  const { x, y, index, prior } = await viewport.evaluate((host, across) => {
    host.scrollLeft = across ? 0 : 500;
    host.scrollTop = across ? 380 : 0;
    const box = host.getBoundingClientRect();
    const headers = host.querySelectorAll<HTMLElement>(
      across ? "th[data-column]" : "th[data-row]",
    );
    const target = Array.from(headers)
      .reverse()
      .find((el) => {
        const r = el.getBoundingClientRect();
        return across
          ? r.left + 12 < box.left + host.clientWidth
          : r.top + 12 < box.top + host.clientHeight;
      })!;
    const r = target.getBoundingClientRect();
    return {
      x: r.left + 8,
      y: r.top + 8,
      index: Number(across ? target.dataset.column : target.dataset.row) + 1,
      prior: across ? host.scrollTop : host.scrollLeft,
    };
  }, horizontal);
  assert(prior > 0);
  await p.mouse.click(x, y, { button: "right" });
  await p
    .getByRole("menuitem", {
      name: horizontal ? "Insert columns right" : "Insert rows below",
      exact: true,
    })
    .click();
  const header = viewport.locator("th[data-" + axis + '="' + index + '"]');
  assert.equal(await header.getAttribute("aria-selected"), "true");
  const { inView, scroll } = await header.evaluate((el, across) => {
    const host = el.closest(".dattam-viewport")!;
    const r = el.getBoundingClientRect(),
      box = host.getBoundingClientRect();
    return {
      inView: across
        ? r.right <= box.left + host.clientWidth + 1
        : r.bottom <= box.top + host.clientHeight + 1,
      scroll: across ? host.scrollTop : host.scrollLeft,
    };
  }, horizontal);
  assert.equal(scroll, prior);
  assert(inView, "Inserted " + axis + " should be in view");
  await viewport.evaluate((el) => el.scrollTo(0, 0));
}

/** Reproduce the independent Calc example with two rows and two columns. */
export async function exerciseBlankInsert(p: Page) {
  const { cell, row, column, label, menu, action, enter, formula } =
    controls(p);
  await insertAtEdge(p, "column");
  await insertAtEdge(p, "row");
  await enter("A1", "2");
  await enter("A2", "3");
  await enter("A3", "4");
  await enter("B1", "=$A1+A$2+$A$3");
  await enter("B2", "=SUM(A1:A3)");
  await row(3).click();
  await row(2).click({ modifiers: ["Shift"] });
  await row(3).click({ button: "right" });
  await menu("Insert rows above").click();
  assert.equal(await label.innerText(), "2:3");
  await formula("B1", "$A1+A$4+$A$5");
  await formula("B4", "SUM(A1:A5)");
  await cell("A1").click();
  await p.keyboard.press("Control+Space");
  await p.keyboard.press("Shift+ArrowRight");
  await column("A").click({ button: "right" });
  await menu("Insert columns left").click();
  assert.equal(await label.innerText(), "A:B");
  await formula("D1", "$C1+C$4+$C$5");
  await formula("D4", "SUM(C1:C5)");
  assert.equal(await cell("D4").innerText(), "9");
  await enter("C2", "7");
  await fileAction(p, "Switch to Sales workbook");
  assert.equal(await cell("E10").innerText(), "$99.00");
  await fileAction(p, "Switch to Book 1");
  assert.equal(await cell("D1").innerText(), "9");
  assert.equal(await cell("D4").innerText(), "16");
  const download = p.waitForEvent("download");
  await fileAction(p, "Download XLSX");
  const file = await download;
  const { workbook } = await decodeXlsx(await readFile(await file.path()));
  const source = (row: number) =>
    readStoredCell(workbook.sheets[0], { row, column: 3 });
  assert.deepEqual(source(0), { formula: "$C1+C$4+$C$5" });
  assert.deepEqual(source(3), { formula: "SUM(C1:C5)" });
  if (process.env.DATTAM_OUTPUT)
    await file.saveAs(process.env.DATTAM_OUTPUT + "/insert.xlsx");
  for (let i = 0; i < 8; i++) await action("Undo").click();
  assert.equal(await cell("A1").innerText(), "");
  assert.equal(await cell("B1").innerText(), "");
  await cell("A1").click();
}

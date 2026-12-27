import { readFile } from "node:fs/promises";
import { decodeXlsx } from "../../packages/xlsx/src/import.js";
import { numberFormatAt, storedCells } from "@dattum/core";
import assert from "node:assert/strict";
import type { Page } from "playwright";

function controls(p: Page) {
  const row = (n: number) =>
    p.getByRole("rowheader", { name: String(n), exact: true });
  const cell = (n: number, x: number) =>
    p.locator('td[data-row="' + (n - 1) + '"][data-column="' + x + '"]');
  const label = p.getByRole("textbox", { name: "Name box", exact: true });
  const scroll = p.locator(".dattum-viewport");
  const action = (name: string) =>
    p
      .getByRole("toolbar", { name: "Home" })
      .getByRole("button", { name, exact: true });
  return { row, cell, label, scroll, action };
}

async function checkSpacing(p: Page) {
  const result = await p
    .locator(".workspace-sheet .dattum-viewport")
    .evaluate((el) => {
      const t = el.querySelector("table")!,
        head = t.tHead!.rows[0].cells,
        cells = t.tBodies[0].rows[1].cells;
      const touch = matchMedia("(pointer:coarse),(max-width:540px)").matches;
      return {
        gutter: head[0].offsetWidth,
        col: head[1].offsetWidth,
        header: head[0].offsetHeight,
        row: cells[0].offsetHeight,
        aligned:
          cells[0].offsetWidth === head[0].offsetWidth &&
          cells[1].offsetWidth === head[1].offsetWidth,
        touch,
        labels: Array.from(t.tBodies[0].rows)
          .slice(0, 10)
          .every((r) =>
            Array.from(r.cells).every((c) => c.clientWidth >= c.scrollWidth),
          ),
      };
    });
  assert.equal(result.gutter, result.touch ? 44 : 36);
  assert.equal(result.row, result.touch ? 28 : 24);
  assert.equal(result.header, result.row);
  assert(result.aligned && result.labels);
  if (!result.touch) assert.equal(result.col, 108);
}

/** Stay aligned when a header is clicked far from the original focus. */
export async function exerciseSalesRows(p: Page) {
  await checkSpacing(p);
  const { row, cell, label, scroll, action } = controls(p);
  await cell(2, 2).click();
  await p.keyboard.press("Shift+Space");
  assert.equal(await label.inputValue(), "2:2");
  await p.keyboard.press("Shift+ArrowDown");
  assert.equal(await label.inputValue(), "2:3");
  assert.equal(await p.locator('tbody th[aria-selected="true"]').count(), 2);
  assert.equal(await p.locator('td[aria-selected="true"]').count(), 52);
  await row(5).click({ modifiers: ["Shift"] });
  assert.equal(await label.inputValue(), "2:5");
  await p.keyboard.press("Escape");
  assert.equal(await label.inputValue(), "C2");
  await cell(2, 2).dblclick();
  const draft = p.getByLabel("Edit cell", { exact: true });
  await draft.press("Shift+Space");
  assert.equal(await draft.inputValue(), "2 ");
  await draft.press("Escape");
  await scroll.evaluate((el) => {
    el.scrollLeft = 1500;
    const height = el.querySelector("tbody tr")!.getBoundingClientRect().height;
    el.scrollTop = height * 38;
  });
  const before = await scroll.evaluate((el) => el.scrollLeft);
  assert(before > 800);
  await row(45).click();
  assert.equal(await label.inputValue(), "45:45");
  assert.equal(await scroll.evaluate((el) => el.scrollLeft), before);
  await p.keyboard.press("Shift+F10");
  await p.getByRole("menu").waitFor();
  await p.keyboard.press("Escape");
  assert.equal(await scroll.evaluate((el) => el.scrollLeft), before);
  await row(41).click({ modifiers: ["Shift"] });
  assert.equal(await label.inputValue(), "41:45");
  const handle = row(42).getByRole("separator");
  const prior = Number(await handle.getAttribute("aria-valuenow"));
  await handle.press("ArrowDown");
  assert(Number(await handle.getAttribute("aria-valuenow")) > prior);
  assert.equal(await label.inputValue(), "41:45");
  await handle.press("Home");
  await row(45).click();
  for (let i = 0; i < 14; i++) await p.keyboard.press("Shift+ArrowDown");
  assert.equal(await label.inputValue(), "45:59");
  assert.equal(await scroll.evaluate((el) => el.scrollLeft), before);
  assert(
    await row(59).evaluate((el) => {
      const box = el.getBoundingClientRect();
      const viewport = el.closest(".dattum-viewport")!;
      return (
        box.bottom <=
        viewport.getBoundingClientRect().top + viewport.clientHeight + 1
      );
    }),
  );
  await p.keyboard.press("Escape");
  assert.equal(await label.inputValue(), "C45");
  assert((await scroll.evaluate((el) => el.scrollLeft)) < before);
  await cell(6, 1).click();
  await p.keyboard.press("Shift+Space");
  await action("Bold").click();
  assert.equal(
    await cell(6, 1).evaluate((e) => getComputedStyle(e).fontWeight),
    "700",
  );
  assert.equal(
    await cell(6, 25).evaluate((e) => getComputedStyle(e).fontWeight),
    "700",
  );
  await action("Undo").click();
  assert.equal(
    await cell(6, 1).evaluate((e) => getComputedStyle(e).fontWeight),
    "400",
  );
  for (const [command, target] of [
    ["Sort and filter", "List range"],
    ["Create table", "Table range"],
    ["Pivot table", "Source range"],
  ]) {
    await row(6).click();
    for (const name of ["Data", command])
      await p.getByRole("menuitem", { name, exact: true }).click();
    const field = p
      .getByRole("complementary")
      .getByLabel(target, { exact: true });
    assert.equal(await field.inputValue(), "");
    await field.press("Escape");
  }
  await cell(2, 2).click();
}

/** Exercise keyboard selection, then style and download 50 whole rows. */
export async function exerciseBlankRows(p: Page) {
  await checkSpacing(p);
  const { cell, label, row, action } = controls(p);
  await cell(1, 0).click();
  await p.keyboard.press("ArrowRight");
  await p.keyboard.press("ArrowDown");
  await p.keyboard.press("Shift+Space");
  await p.keyboard.press("Shift+ArrowUp");
  assert.equal(await label.inputValue(), "1:2");
  await p.keyboard.press("Control+Space");
  assert.equal(await label.inputValue(), "B:B");
  await p.keyboard.press("Shift+Space");
  assert.equal(await label.inputValue(), "1:1");
  await p.keyboard.press("ArrowDown");
  assert.equal(await label.inputValue(), "B2");
  await p.keyboard.press("F2");
  await p.keyboard.type("row example");
  await p.keyboard.press("Enter");
  assert.equal(await cell(2, 1).innerText(), "row example");
  await p.keyboard.press("Control+z");
  assert.equal(await cell(2, 1).innerText(), "");
  await row(54).click();
  await row(5).click({ modifiers: ["Shift"] });
  assert.equal(await label.inputValue(), "5:54");
  await action("Percent style").click();
  await action("Bold").click();
  await cell(5, 1).click();
  await p.keyboard.press("Control+Space");
  await action("Currency").click();
  await cell(5, 2).click();
  await action("Number format").click();
  await p.getByRole("menuitemradio", { name: "General", exact: true }).click();
  await cell(5, 0).click();
  await p.keyboard.type("10");
  await p.keyboard.press("Enter");
  assert.equal(await cell(5, 0).innerText(), "10.0%");
  const download = p.waitForEvent("download");
  for (const name of ["File", "Download XLSX"])
    await p.getByRole("menuitem", { name, exact: true }).click();
  const file = await download;
  const bytes = await readFile(await file.path());
  assert(bytes.length < 12000);
  const { workbook: b } = await decodeXlsx(bytes);
  const code = (row: number, column: number) =>
    numberFormatAt(b, { sheetId: b.sheets[0].id, row, column });
  assert.equal(code(4, 2), "General");
  assert.equal(code(4, 1), '"$"#,##0.00');
  assert.equal(code(53, 16383), "0.0%");
  assert.equal(code(54, 0), "General");
  assert.equal(
    [...storedCells(b.sheets[0])].find((c) => c.row === 4 && c.column === 0)
      ?.value,
    0.1,
  );
  if (process.env.DATTUM_OUTPUT)
    await file.saveAs(process.env.DATTUM_OUTPUT + "/rows.xlsx");
  for (let i = 0; i < 5; i++) await action("Undo").click();
  await cell(1, 0).click();
  assert.equal(await cell(5, 0).innerText(), "");
  assert.equal(
    await cell(5, 0).evaluate((e) => getComputedStyle(e).fontWeight),
    "400",
  );
}

/** Chromium may adjust a finger tap to a nearby interactive separator. */
export async function exerciseTouchRows(
  browser: import("playwright").Browser,
  base: string,
) {
  const page = await browser.newPage({
    viewport: { width: 375, height: 800 },
    hasTouch: true,
    isMobile: true,
  });
  try {
    page.setDefaultTimeout(4000);
    await page.goto(new URL("spreadsheet/", base).href);
    await checkSpacing(page);
    const { row, label, scroll } = controls(page);
    await row(2).tap();
    await page.waitForFunction(
      () =>
        document.querySelector<HTMLInputElement>(".dattum-name-box")?.value ===
        "2:2",
    );
    const target = await row(6).boundingBox();
    assert(target);
    const cdp = await page.context().newCDPSession(page);
    for (let i = 0; i < 8; i++) {
      await cdp.send("Input.dispatchTouchEvent", {
        type: i === 0 ? "touchStart" : i === 7 ? "touchEnd" : "touchMove",
        touchPoints:
          i === 7
            ? []
            : [
                {
                  x: target.x + target.width / 2,
                  y: target.y + target.height / 2 - i * 13,
                },
              ],
      });
    }
    await page.waitForFunction(
      () => document.querySelector(".dattum-viewport")!.scrollTop > 20,
    );
    assert((await scroll.evaluate((el) => el.scrollTop)) > 20);
    assert.equal(await label.inputValue(), "2:2");
  } finally {
    await page.close();
  }
}

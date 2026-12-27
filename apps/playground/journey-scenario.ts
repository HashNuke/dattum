import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import { join } from "node:path";
import { unzipSync, strFromU8 } from "fflate";
import type { Browser, Page } from "playwright";
import { controls } from "./line-controls.js";
import { fileAction } from "./starter-scenario.js";

function exercise(p: Page) {
  const { menu, cell } = controls(p);
  const pane = p.getByRole("complementary", { name: "Workbook exercise" });
  const button = (name: string) => p.getByRole("button", { name, exact: true });
  async function begin() {
    await menu("Go to").click();
    await menu("Show steps").click();
    await button("Start exercise").press("Enter");
    await pane.waitFor();
    assert.equal(await p.getByRole("dialog").count(), 0);
    assert(await pane.evaluate((el) => el.contains(document.activeElement)));
  }
  async function select(start: string, end: string) {
    await cell(start).click();
    await cell(end).click({ modifiers: ["Shift"] });
  }
  async function next(title: string) {
    await pane.getByRole("button", { name: "Next", exact: true }).click();
    const heading = pane.getByRole("heading", { name: title });
    await heading.waitFor();
    assert(
      await heading.evaluate((el) => el === document.activeElement),
      "Keyboard focus follows the current step",
    );
  }
  return { pane, button, begin, select, next };
}

async function records(p: Page, sales: boolean) {
  const { menu, cell } = controls(p);
  const { button, pane, next } = exercise(p);
  await next("Sort the list");
  await menu("Data").click();
  await menu("Sort and filter").click();
  await pane.waitFor({ state: "hidden" });
  await p.getByLabel("List range").fill(sales ? "A1:G9" : "A1:C4");
  await p.getByLabel("First row has headers").check();
  await button("Open list").click();
  await button("Sort Units").press("Enter");
  await button("Sort Units").press("Enter");
  const grid = p.getByRole("grid", { name: "Filtered records" });
  assert.deepEqual(
    await grid.locator("tbody tr th").allTextContents(),
    sales ? ["2", "6", "4", "8", "9", "5", "7", "3"] : ["3", "4", "2"],
  );
  await button("Back to sheet").press("Enter");
  await pane.getByRole("heading", { name: "Sort the list" }).waitFor();
  assert.equal(await p.locator("td:focus").count(), 1);
  assert.equal(await cell(sales ? "B2" : "A2").innerText(), "Tea");
}

async function recovery(p: Page, sales: boolean) {
  const { menu, action, cell } = controls(p);
  const { button, select, pane, next } = exercise(p);
  await next("Recover a download");
  const start = sales ? "C2" : "B2";
  await select(start, sales ? "C9" : "B4");
  await menu("Format").click();
  await menu("Conditional formatting").click();
  await p.getByLabel("Comparison", { exact: true }).fill(start + ">=3");
  await button("Add rule").click();
  const color = () =>
    cell(sales ? "C2" : "B3").evaluate(
      (e) => getComputedStyle(e).backgroundColor,
    );
  const tinted = await color();
  await button("Close conditional formatting").click();
  await pane.getByRole("heading", { name: "Recover a download" }).waitFor();
  await fileAction(p, "Download XLSX");
  await p
    .getByText(/Cannot export conditional rules/)
    .first()
    .waitFor();
  await action("Undo").click();
  assert.notEqual(await color(), tinted);
}

async function download(p: Page, sales: boolean, scale: number) {
  const [file] = await Promise.all([
    p.waitForEvent("download"),
    fileAction(p, "Download XLSX"),
  ]);
  if (process.env.DATTUM_OUTPUT)
    await file.saveAs(
      join(
        process.env.DATTUM_OUTPUT,
        "exercise-" + (sales ? "sales" : "blank") + "-" + scale + ".xlsx",
      ),
    );
  const path = await file.path();
  const parts = unzipSync(await readFile(path));
  const xml = strFromU8(parts["xl/worksheets/sheet1.xml"]);
  assert(xml.includes(sales ? "SUM(E2:E9)" : "SUM(C2:C4)"));
  assert(xml.includes(sales ? 'ref="A10:D10"' : 'ref="A5:B5"'));
  return { path, parts };
}

async function copies(p: Page, sales: boolean, touch: boolean) {
  const { menu, cell } = controls(p);
  const { next, pane } = exercise(p);
  await next("Compare two copies");
  async function zoom(n: number) {
    await menu("View").click();
    await p
      .getByRole("menuitemcheckbox", { name: "Zoom " + n + "%", exact: true })
      .click();
    assert.equal(
      await p
        .getByRole("grid")
        .evaluate((e) => Number(getComputedStyle(e).zoom)),
      n / 100,
    );
  }
  await zoom(50);
  const first = await download(p, sales, 50);
  await cell("A1").click();
  await zoom(200);
  const handle = p.getByRole("separator", {
    name: "Resize column A",
    exact: true,
  });
  const initial = Number(await handle.getAttribute("aria-valuenow"));
  const width = async () => (await cell("A1").boundingBox())!.width;
  const before = await width();
  const rect = (await handle.boundingBox())!;
  const x = rect.x + rect.width / 2,
    y = rect.y + rect.height / 2;
  assert(
    await handle.evaluate(
      (el, { x, y }) => el.contains(document.elementFromPoint(x, y)),
      { x, y },
    ),
    "The resize handle is reachable at 200%",
  );
  await p.mouse.move(x, y);
  await p.mouse.down();
  await p.mouse.move(x + 16, y);
  await p.mouse.up();
  assert.equal(Number(await handle.getAttribute("aria-valuenow")), initial + 8);
  assert(Math.abs((await width()) - before - 16) <= 1);
  const second = await download(p, sales, 200);
  assert.deepEqual(
    second.parts,
    first.parts,
    "Zoom and manual width must not rewrite package content",
  );
  await zoom(100);
  await handle.press("Home");
  const done = pane.getByRole("button", { name: "Finish", exact: true });
  if (touch) await done.tap();
  else await done.click();
  await pane.waitFor({ state: "hidden" });
  assert.equal(await p.locator("td:focus").count(), 1);
  const original = await p.getByRole("main").getAttribute("aria-label");
  const [chooser] = await Promise.all([
    p.waitForEvent("filechooser"),
    fileAction(p, "Open XLSX"),
  ]);
  await chooser.setFiles(second.path);
  // Source and import share the same sheet name. Wait for the worker result.
  await p.locator(".workspace-import").waitFor();
  await p
    .getByRole("grid", { name: sales ? "Sales" : "Sheet 1", exact: true })
    .waitFor();
  assert.equal(await cell(sales ? "B2" : "A2").innerText(), "Tea");
  assert.equal(await cell(sales ? "C2" : "B2").innerText(), sales ? "4" : "2");
  await cell(sales ? "E10" : "C5").click();
  assert.equal(
    await p.getByLabel("Cell value", { exact: true }).inputValue(),
    sales ? "=SUM(E2:E9)" : "=SUM(C2:C4)",
  );
  await fileAction(p, "Switch to " + original);
  assert.equal(
    await cell(sales ? "E10" : "C5").innerText(),
    sales ? "$99.00" : "$38.00",
  );
}

/** Follow the visible steps through the ordinary spreadsheet controls. */
export async function exerciseWorkbooks(browser: Browser, base: string) {
  for (const touch of [false, true]) {
    const p = await browser.newPage({
      viewport: { width: touch ? 375 : 1240, height: 800 },
      hasTouch: touch,
    });
    const errors: Error[] = [];
    p.on("pageerror", (error) => errors.push(error));
    p.setDefaultTimeout(4800);
    try {
      await p.goto(new URL("spreadsheet/", base).href);
      const { begin, select, next, pane } = exercise(p);
      const { action, cell, enter, formula } = controls(p);
      await cell("Z80").click();
      await begin();
      assert(
        await cell("Z80").evaluate((el) => {
          const area = el.closest(".dattum-viewport")!.getBoundingClientRect();
          const rect = el.getBoundingClientRect();
          return rect.bottom <= area.bottom + 1 && rect.right <= area.right + 1;
        }),
        "The selected Z80 stays visible when the exercise opens",
      );
      await begin();
      assert.match(await pane.innerText(), /\$90\.00/);
      await enter("C2", "4");
      await formula("E2", "C2*D2");
      assert.equal(await cell("E10").innerText(), "$99.00");
      await next("Style the total");
      await pane.getByRole("button", { name: "Previous" }).click();
      assert.match(await pane.innerText(), /\$90\.00/);
      await next("Style the total");
      await cell("C2").click();
      await action("Bold").click();
      await select("A10", "D10");
      await action("Merge cells").click();
      assert.equal(await cell("A10").getAttribute("colspan"), "4");
      await records(p, true);
      await recovery(p, true);
      await copies(p, true, touch);
      await p.context().setOffline(true);
      await fileAction(p, "New blank workbook");
      await begin();
      for (const [row, values] of [
        ["Product", "Units", "Amount"],
        ["Tea", "2", "6"],
        ["Coffee", "4", "20"],
        ["Cocoa", "3", "12"],
      ].entries()) {
        await cell("A" + (row + 1)).click();
        for (const [column, text] of values.entries()) {
          await p.keyboard.type(text);
          await p.keyboard.press(column === 2 ? "Enter" : "Tab");
        }
      }
      assert.equal(await cell("C4").innerText(), "12");
      await next("Style the total");
      await enter("A5", "Total");
      await enter("C5", "=SUM(C2:C4)");
      await select("C2", "C5");
      await action("Currency").click();
      await cell("C5").click();
      await action("Bold").click();
      await select("A5", "B5");
      await action("Merge cells").click();
      assert.equal(await cell("C5").innerText(), "$38.00");
      await records(p, false);
      await recovery(p, false);
      await copies(p, false, touch);
      await fileAction(p, "Switch to Sales workbook");
      assert.equal(await cell("E10").innerText(), "$99.00");
      assert.deepEqual(errors, []);
    } finally {
      await p.close();
    }
  }
}

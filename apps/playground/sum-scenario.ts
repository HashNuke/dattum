import assert from "node:assert/strict";
import type { Browser, Page } from "playwright";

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
  if (process.env.DATTUM_OUTPUT)
    await file.saveAs(process.env.DATTUM_OUTPUT + "/sum.xlsx");
  assert.equal(await file.failure(), null);
  await tool("Undo").click();
  await tool("Undo").click();
  assert.equal(await cell("A3").innerText(), "5");
  await tool("Undo").click();
  assert.equal(await cell("A3").innerText(), "");
}

/** Correctable selection problems go beside the sheet tabs, keeping grid focus. */
export async function exerciseAutoSumWarnings(browser: Browser, base: string) {
  for (const width of [320, 1240]) {
    const p = await browser.newPage({
      viewport: { width, height: 700 },
      hasTouch: width < 500,
    });
    p.setDefaultTimeout(4500);
    const errors: Error[] = [];
    p.on("pageerror", (e) => errors.push(e));
    const { cell, tool, menu } = controls(p);
    const warning = p.locator('.worksheet-notice[data-severity="warning"]');
    const dismiss = p.getByRole("button", { name: "Dismiss notification" });
    const sum = async () => {
      await menu("Formulas").click();
      await menu("AutoSum").press("Enter");
    };
    const check = async (at: string) => {
      await warning.getByRole("status").filter({ hasText: at }).waitFor();
      assert.equal(await p.getByText(/Choose an empty output cell/).count(), 1);
      assert.equal(await warning.getByRole("alert").count(), 0);
      assert.equal(
        await warning.getByRole("img", { name: "Warning" }).count(),
        1,
      );
      const note = (await warning.boundingBox())!;
      const tabs = (await p
        .getByRole("navigation", { name: "Worksheets" })
        .boundingBox())!;
      assert(
        note.x >= 0 &&
          note.x + note.width <= width + 1 &&
          note.y + note.height <= tabs.y + 1 &&
          tabs.y < 700,
      );
      assert(await dismiss.isVisible());
    };
    try {
      await p.goto(new URL("spreadsheet/", base).href);
      await cell("C2").click();
      const top = (await cell("C2").boundingBox())!.y;
      await tool("AutoSum").click();
      await check("C2");
      assert.equal((await cell("C2").boundingBox())!.y, top);
      assert(await cell("C2").evaluate((e) => e === document.activeElement));
      // Repeating the same correction should change the existing live region.
      const repeated = await warning
        .getByRole("status")
        .evaluateHandle((node) => {
          const state = { changed: false };
          const observer = new MutationObserver(() => {
            state.changed = true;
            observer.disconnect();
          });
          observer.observe(node, {
            childList: true,
            subtree: true,
            characterData: true,
          });
          return state;
        });
      await sum();
      await p.waitForFunction((state) => state.changed, repeated);
      await repeated.dispose();
      await check("C2");
      await dismiss.click();
      await warning.waitFor({ state: "hidden" });
      await cell("C3").click({ modifiers: ["Shift"] });
      await sum();
      await check("C4");
      await cell("C10").click();
      await warning.waitFor({ state: "hidden" });
      await sum();
      assert.equal(await cell("C10").innerText(), "20");
      await sum();
      await check("C10");
      await p.keyboard.press("Delete");
      await warning.waitFor({ state: "hidden" });
      assert.equal(await cell("C10").innerText(), "");
      assert(await cell("C10").evaluate((e) => e === document.activeElement));
      await cell("C2").click();
      await sum();
      await check("C2");
      await cell("E2").click({ modifiers: ["Shift"] });
      await warning.waitFor({ state: "hidden" });
      await tool("Merge cells").click();
      await p
        .getByRole("dialog")
        .getByRole("button", { name: "Merge", exact: true })
        .click();
      const undo = p.getByRole("button", { name: "Undo merge" });
      await undo.waitFor();
      await undo.click();
      assert.equal(await cell("E10").innerText(), "$90.00");
      if (width < 500) {
        await p.setViewportSize({ width: 375, height: 320 });
        await cell("C2").click();
        await p.getByRole("button", { name: "Expand formula bar" }).click();
        await tool("AutoSum").click();
        await warning.waitFor();
        const box = (await warning.boundingBox())!;
        assert(box.y >= 0 && box.y + box.height <= 320);
        assert(await cell("C2").evaluate((e) => e === document.activeElement));
        await dismiss.click();
        await warning.waitFor({ state: "hidden" });
      }
      assert.deepEqual(errors, []);
    } finally {
      await p.close();
    }
  }
}

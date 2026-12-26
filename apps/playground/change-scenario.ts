import assert from "node:assert/strict";
import type { Browser, Page } from "playwright";
import { controls } from "./line-controls.js";
import { fileAction } from "./starter-scenario.js";

function changeControls(p: Page) {
  const { menu } = controls(p);
  const pane = p.getByRole("complementary", { name: "Review changes" });
  const button = (name: string) => p.getByRole("button", { name, exact: true });
  const markers = pane.getByRole("checkbox", { name: "Mark changed cells" });
  const baseline = button("Set new baseline");
  const confirm = button("Confirm baseline");
  async function open() {
    await menu("Edit").click();
    await menu("Review changes").press("Enter");
    await pane.waitFor();
  }
  return { pane, button, markers, baseline, confirm, open };
}

async function edits(p: Page, touch: boolean) {
  const { cell, enter, action } = controls(p);
  const { pane, button, markers, baseline, confirm, open } = changeControls(p);
  await enter("C2", "4");
  await button("Inventory").click();
  await enter("C2", "7");
  await button("Sales").click();
  await open();
  assert.match(await pane.innerText(), /2 cells changed/);
  assert((await pane.getByRole("combobox").boundingBox())!.width > 120);
  assert(
    (await pane.locator(".change-baseline p").first().boundingBox())!.width >
      220,
  );
  const jump = button("Go to C2");
  assert.deepEqual(await jump.locator("span").allTextContents(), [
    "C2",
    "2",
    "4",
  ]);
  if (touch) await markers.tap();
  else await markers.check();
  assert.equal(
    await cell("C2").getAttribute("aria-description"),
    "Changed since baseline",
  );
  assert.equal(await p.locator("td[data-dirty]").count(), 1);
  await pane.getByRole("combobox").selectOption("inventory");
  assert.deepEqual(await jump.locator("span").allTextContents(), [
    "C2",
    "4",
    "7",
  ]);
  await button("Inventory").click();
  await button("Sales").click();
  assert.equal(await pane.getByRole("combobox").inputValue(), "sales");
  await pane.getByRole("combobox").selectOption("inventory");
  await jump.click();
  assert((await button("Inventory").getAttribute("aria-pressed")) === "true");
  assert(await cell("C2").evaluate((el) => el === document.activeElement));
  await pane.press("Escape");
  assert(await cell("C2").evaluate((el) => el.hasAttribute("data-dirty")));
  await fileAction(p, "New blank workbook");
  await open();
  assert(!(await markers.isChecked()));
  assert(await baseline.isDisabled());
  if (!touch) {
    await cell("A1").click();
    await cell("A1").evaluate((td) => {
      const data = new DataTransfer();
      data.setData(
        "text/plain",
        Array.from({ length: 101 }, (_, i) => String(i + 1)).join("\n"),
      );
      td.dispatchEvent(
        new ClipboardEvent("paste", {
          clipboardData: data,
          bubbles: true,
          cancelable: true,
        }),
      );
    });
    assert(await baseline.isDisabled());
    await button("Confirm paste").click();
    assert.match(await pane.innerText(), /Showing 100 of 101 changed cells/);
    assert.equal(
      await pane.getByRole("button", { name: /^Go to / }).count(),
      100,
    );
    await button("Go to A100").press("Enter");
    assert(await cell("A100").evaluate((el) => el === document.activeElement));
    await action("Undo").click();
    assert(await baseline.isDisabled());
  }
  await fileAction(p, "Switch to Sales workbook");
  await open();
  assert(await markers.isChecked());
  await baseline.click();
  await action("Undo").click();
  assert(!(await confirm.count()));
  assert.match(await pane.innerText(), /1 cell changed/);
  await action("Redo").click();
  await cell("C2").dblclick();
  const field = p.locator("td textarea");
  await field.fill("22");
  assert(await baseline.isDisabled());
  assert(await jump.isDisabled());
  await field.press("Escape");
  await baseline.press("Enter");
  const cancel = pane.getByRole("button", { name: "Cancel", exact: true });
  assert(await cancel.evaluate((el) => el === document.activeElement));
  await cancel.press("Enter");
  assert(await baseline.evaluate((el) => el === document.activeElement));
  await baseline.press("Enter");
  await confirm.press("Enter");
  assert(await markers.evaluate((el) => el === document.activeElement));
  await pane.getByText("No changes", { exact: true }).waitFor();
  assert.equal(await p.locator("td[data-dirty]").count(), 0);
  await action("Undo").click();
  assert.deepEqual(await jump.locator("span").allTextContents(), [
    "C2",
    "7",
    "4",
  ]);
  await action("Redo").click();
  await cell("D4").click();
  await action("Bold").click();
  assert.match(await pane.innerText(), /Formatting/);
  assert.equal(await p.locator("td[data-dirty]").count(), 0);
  await action("Undo").click();
  await button("Sales").click();
  await enter("E2", "=C2*10");
  assert.deepEqual(await button("Go to E2").locator("span").allTextContents(), [
    "E2",
    "=C2*D2",
    "=C2*10",
  ]);
  await action("Undo").click();
  await markers.uncheck();
  await pane.press("Escape");
}

async function imports(p: Page) {
  const { cell } = controls(p);
  const { pane, markers, open, button } = changeControls(p);
  const [picker] = await Promise.all([
    p.waitForEvent("filechooser"),
    fileAction(p, "Open XLSX"),
  ]);
  await picker.setFiles("packages/xlsx/fixtures/stock.xlsx");
  await button("Orders").click();
  await cell("B2").dblclick();
  const field = p.locator("td textarea");
  await field.fill("17");
  await field.press("Enter");
  await open();
  await markers.check();
  assert.equal(
    await cell("B2").getAttribute("aria-description"),
    "Changed since baseline",
  );
  assert(!(await pane.innerText()).includes("B2*2"));
  await pane.press("Escape");
  const jump = p.getByLabel("Go to cell", { exact: true });
  await jump.fill("Z50000");
  await jump.press("Enter");
  await cell("Z50000").waitFor();
  assert.equal(await p.locator("td[data-dirty]").count(), 0);
  await open();
  await button("Go to B2").click();
  await cell("B2").waitFor();
  assert(
    await cell("B2").evaluate(
      (el) => el === document.activeElement && el.hasAttribute("data-dirty"),
    ),
  );
  await button("Stock").click();
  assert.equal(await p.locator("td[data-dirty]").count(), 0);
  await button("Orders").click();
  assert.equal(
    await cell("B2").getAttribute("aria-description"),
    "Changed since baseline",
  );
  await markers.uncheck();
  assert.equal(await p.locator("td[data-dirty]").count(), 0);
  p.once("dialog", (dialog) => dialog.accept());
  await fileAction(p, "Close workbook");
  await pane.waitFor({ state: "detached" });
  await button("Sales").waitFor();
}

/** Exercise change tracking on all three document kinds using the production UI. */
export async function exerciseChanges(browser: Browser, base: string) {
  for (const touch of [false, true]) {
    const p = await browser.newPage({
      viewport: { width: touch ? 375 : 1240, height: 800 },
      hasTouch: touch,
    });
    p.setDefaultTimeout(4500);
    const errors: Error[] = [];
    p.on("pageerror", (error) => errors.push(error));
    try {
      await p.goto(new URL("spreadsheet/", base).href);
      if (touch) {
        await p.setViewportSize({ width: 568, height: 320 });
        const { open, pane } = changeControls(p);
        await controls(p).action("Bold").click();
        await open();
        assert(
          await pane.getByRole("combobox").evaluate((el) => {
            const rect = el.getBoundingClientRect();
            return rect.top >= 0 && rect.bottom <= window.innerHeight;
          }),
          "Worksheet control is outside the viewport",
        );
        await p.keyboard.press("Escape");
        await pane.waitFor({ state: "detached" });
        await p.setViewportSize({ width: 375, height: 800 });
        await controls(p).action("Undo").click();
      }
      await edits(p, touch);
      await Promise.all([
        p.waitForEvent("download"),
        fileAction(p, "Download XLSX"),
      ]);
      await p.context().setOffline(true);
      await imports(p);
      assert.deepEqual(errors, []);
    } finally {
      await p.close();
    }
  }
}

import assert from "node:assert/strict";
import type { Browser, Page } from "playwright";
import { controls } from "./line-controls.js";
import { fileAction } from "./starter-scenario.js";

function conditions(p: Page) {
  const { menu, cell } = controls(p);
  const pane = p.getByRole("complementary", { name: "Conditional formatting" });
  const button = (name: string) =>
    pane.getByRole("button", { name, exact: true });
  const field = pane.getByRole("textbox", { name: "Comparison" });
  const color = (at: string) =>
    cell(at).evaluate((el) => getComputedStyle(el).backgroundColor);
  const open = async () => {
    await menu("Format").click();
    await menu("Conditional formatting").press("Enter");
    await pane.waitFor();
  };
  return { pane, button, field, color, open };
}

const green = "rgb(205, 241, 220)";
async function sales(p: Page, touch: boolean) {
  const { cell, enter, action, menu } = controls(p);
  const { pane, button, field, color, open } = conditions(p);
  await enter("I2", "3");
  await cell("C9").click();
  await cell("C2").click({ modifiers: ["Shift"] });
  await open();
  assert.match(await pane.innerText(), /C2:C9/);
  await field.fill("C2>=SUM(A1)");
  await pane.getByRole("alert").waitFor();
  assert(await button("Add rule").isDisabled());
  await field.fill("C2>E2");
  await pane
    .getByText("C2 skipped. The comparison uses a formula or error.", {
      exact: true,
    })
    .waitFor();
  await field.fill("=C2>=$I$2");
  await pane.getByText("C2 does not match.", { exact: true }).waitFor();
  if (touch) await button("Green fill").tap();
  else await button("Green fill").click();
  await button("Add rule").press("Enter");
  assert(
    await field.evaluate((el) => document.activeElement === el),
    "Expected comparison focus after a rule action",
  );
  assert.match(await pane.innerText(), /1 of 32/);
  assert.equal(await color("C4"), green);
  assert.equal(await color("C6"), green);
  assert.notEqual(await color("C2"), green);
  await enter("I2", "4");
  assert.notEqual(await color("C4"), green);
  assert.equal(await color("C6"), green);
  await action("Undo").click();
  assert.equal(await color("C4"), green);
  await action("Redo").click();
  assert.notEqual(await color("C4"), green);
  await button("Edit rule 1").click();
  assert.equal((await field.inputValue()).replace(/^=/, ""), "C2>=$I$2");
  assert(
    await field.evaluate(
      (el: HTMLInputElement) =>
        document.activeElement === el &&
        el.selectionStart === 0 &&
        el.selectionEnd === el.value.length,
    ),
  );
  await field.pressSequentially("C2>=2");
  assert.equal(await field.inputValue(), "C2>=2");
  await button("Update rule").click();
  assert(
    await field.evaluate((el) => document.activeElement === el),
    "Expected comparison focus after a rule action",
  );
  assert.equal(await color("C2"), green);
  assert.equal(await cell("C2").innerText(), "2");
  await menu("Edit").click();
  await menu("Review changes").click();
  const changes = p.getByRole("complementary", { name: "Review changes" });
  assert.match(await changes.innerText(), /Conditional formatting/);
  await changes.press("Escape");
  await open();
  await fileAction(p, "Download XLSX");
  await p
    .getByText(/Cannot export conditional rules/)
    .first()
    .waitFor();
  await p.getByRole("button", { name: "Inventory", exact: true }).click();
  assert.equal(await button("Edit rule 1").count(), 0);
  await button("Go to Sales C2:C9").click();
  assert(await cell("C2").evaluate((el) => el === document.activeElement));
  await button("Edit rule 1").click();
  await button("Remove rule").click();
  assert(
    await field.evaluate((el) => document.activeElement === el),
    "Expected comparison focus after a rule action",
  );
  assert.notEqual(await color("C2"), green);
  await action("Undo").click();
  assert.equal(await color("C2"), green);
  await action("Redo").click();
  assert.notEqual(await color("C2"), green);
  await pane.press("Escape");
  const [download] = await Promise.all([
    p.waitForEvent("download"),
    fileAction(p, "Download XLSX"),
  ]);
  await p.context().setOffline(true);
  await fileAction(p, "New blank workbook");
  await enter("A1", "8");
  await cell("A1").click();
  await open();
  await field.fill("A1>6");
  await button("Green fill").click();
  await button("Add rule").click();
  assert.equal(await color("A1"), green);
  // A second rule can apply to the same range. Earlier matching stops win.
  await button("Edit rule 1").click();
  await pane.getByRole("checkbox", { name: "Stop after a match" }).check();
  await button("Update rule").click();
  await field.fill("A1>2");
  await button("Rose fill").click();
  assert.match(await pane.innerText(), /blocked by an earlier rule/);
  await button("Add rule").click();
  assert.equal(await color("A1"), green);
  await button("Edit rule 2").click();
  await button("Remove rule").click();
  assert.equal(await color("A1"), green);
  await field.fill("B1>A1");
  await cell("C9").click();
  assert.equal(await field.inputValue(), "C9>=3");
  await field.fill("A1>6");
  await pane.press("Escape");
  const [picker] = await Promise.all([
    p.waitForEvent("filechooser"),
    fileAction(p, "Open XLSX"),
  ]);
  await picker.setFiles(await download.path());
  await p.locator(".workspace-import").waitFor();
  await p.getByRole("grid", { name: "Sales", exact: true }).waitFor();
  assert.equal(await cell("C2").innerText(), "2");
  assert.notEqual(await color("C2"), green);
  const target = p.getByLabel("Go to cell", { exact: true });
  await target.fill("I2");
  await target.press("Enter");
  assert.equal(await cell("I2").innerText(), "4");
  assert.equal(await menu("Format").count(), 0);
  await fileAction(p, "Switch to Book 1");
  assert.equal(await color("A1"), green);
}

/** Change a threshold, test recovery from a blocked download and reopen a clean copy. */
export async function exerciseConditionalFormatting(
  browser: Browser,
  base: string,
) {
  for (const touch of [false, true]) {
    const p = await browser.newPage({
      viewport: { width: touch ? 375 : 1240, height: 800 },
      hasTouch: touch,
    });
    p.setDefaultTimeout(5000);
    const errors: Error[] = [];
    p.on("pageerror", (error) => errors.push(error));
    try {
      await p.goto(new URL("spreadsheet/", base).href);
      await sales(p, touch);
      assert.deepEqual(errors, []);
    } finally {
      await p.close();
    }
  }
}

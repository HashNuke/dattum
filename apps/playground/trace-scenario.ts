import assert from "node:assert/strict";
import type { Page } from "playwright";

function controls(p: Page) {
  const panel = p.getByRole("complementary", { name: "Formula trace" });
  const button = (name: string) =>
    panel.getByRole("button", { name, exact: true });
  const cell = (at: string) =>
    p.locator(
      `td[data-column="${at.charCodeAt(0) - 65}"][data-row="${Number(at.slice(1)) - 1}"]`,
    );
  const edit = async (at: string, text: string) => {
    await cell(at).click();
    await p.keyboard.type(text);
    await p.keyboard.press("Enter");
  };
  const open = async (direction: "Precedents" | "Dependents") => {
    await p.getByRole("menuitem", { name: "Formulas", exact: true }).click();
    await p
      .getByRole("menuitem", { name: "Trace " + direction, exact: true })
      .press("Enter");
    await panel.waitFor({ timeout: 3000 });
  };
  const target = panel.getByLabel("New reference");
  return { panel, button, cell, edit, open, target };
}

/** Trace a sale through the amount and totals, then check a cross-sheet input. */
export async function exerciseSalesTrace(p: Page) {
  const { panel, button, cell, edit, open, target } = controls(p);
  await cell("C2").click();
  await open("Dependents");
  await panel.getByText("Sales!C2", { exact: true }).waitFor();
  const original = p.viewportSize();
  if (original && original.width <= 375) {
    await p.setViewportSize({ width: 320, height: 568 });
    const tabs = p.getByRole("navigation", { name: "Worksheets" });
    assert(
      await tabs.getByRole("button", { name: "Inventory" }).evaluate((el) => {
        const r = el.getBoundingClientRect();
        return el.contains(
          document.elementFromPoint(r.x + r.width / 2, r.y + r.height / 2),
        );
      }),
      "the grid must not cover sheet tabs on short phones",
    );
    await p.setViewportSize(original);
  }
  await button("Sales!E2").waitFor();
  assert.equal(await button("Sales!G2").count(), 0);
  await panel.getByLabel("Include downstream formulas").check();
  await button("Sales!G2").waitFor();
  await button("Sales!E10").waitFor();
  await button("Sales!G10").waitFor();
  await panel.getByRole("checkbox", { name: /Replace C2 in Sales!E2/ }).check();
  await target.fill("A0");
  await button("Review changes").click();
  await panel.getByRole("alert").waitFor();
  assert(
    await panel.getByRole("alert").evaluate((el) => {
      const a = el.getBoundingClientRect(),
        box = el.closest(".pane-content")!.getBoundingClientRect();
      return a.top >= box.top && a.bottom <= box.bottom;
    }),
    "show invalid addresses without scrolling",
  );
  await target.fill("C3");
  await button("Review changes").click();
  await panel.getByText("=C3*D2", { exact: true }).waitFor();
  await button("Cancel").click();
  assert(
    await target.evaluate((el) => document.activeElement === el),
    "return to the address after cancelling",
  );
  assert.equal(await cell("E2").innerText(), "$18.00");
  await button("Review changes").click();
  await button("Apply changes").click();
  assert.equal(await cell("E2").innerText(), "$4.50");
  await p.getByRole("button", { name: "Undo", exact: true }).click();
  assert.equal(await cell("E2").innerText(), "$18.00");
  await button("Sales!E2").click();
  assert.equal(await cell("E2").getAttribute("tabindex"), "0");
  await open("Precedents");
  await button("Sales!D2").waitFor();
  await cell("E10").click();
  await button("Sales!E2:E9").click();
  assert.equal(await p.locator('td[aria-selected="true"]').count(), 8);
  await button("Close formula trace").click();
  assert.equal(await panel.count(), 0);
  assert.equal(await p.locator("td:focus").count(), 1);
  await edit("H1", "=Inventory!B2");
  await cell("H1").click();
  await open("Precedents");
  await button("Inventory!B2").click();
  assert.equal(await cell("B2").innerText(), "24");
  await open("Dependents");
  await button("Sales!H1").click();
  await button("Close formula trace").press("Escape");
  assert.equal(await panel.count(), 0);
  assert.equal(await cell("H1").innerText(), "24");
  await p.keyboard.press("Control+z");
  assert.equal(await cell("H1").innerText(), "");
  await cell("C2").click();
  await open("Dependents");
  await cell("E2").dblclick();
  await p.keyboard.press("Home");
  await p.keyboard.press("ArrowRight");
  await button("Close formula trace").click();
  assert.equal(
    await cell("E2").locator("textarea:focus").count(),
    1,
    "closing the pane resumes the active in-cell edit",
  );
  await p.keyboard.type("9");
  assert.equal(await cell("E2").locator("textarea").inputValue(), "=9C2*D2");
  await p.keyboard.press("Escape");
}
/** Check an observed address and replace one of two identical static occurrences. */
export async function exerciseBlankTrace(p: Page) {
  const { panel, button, cell, edit, open, target } = controls(p);
  await edit("A7", "3");
  await edit("A8", "7");
  await edit("B7", "=A7+A7");
  await edit("C7", '=INDIRECT("A7")');
  await cell("A7").click();
  await open("Dependents");
  await panel.getByText("Observed at runtime", { exact: true }).waitFor();
  const options = panel.getByRole("checkbox", { name: /Replace A7 in / });
  assert.equal(await options.count(), 2);
  await options.last().check();
  await target.fill("A8");
  await button("Review changes").click();
  await panel.getByText("=A7+A8", { exact: true }).waitFor();
  await panel.getByText(/1 other.*unchanged/).waitFor();
  await cell("A8").click();
  assert.equal(await button("Apply changes").count(), 0);
  assert.equal(await cell("B7").innerText(), "6");
  await cell("A7").click();
  await options.last().check();
  await target.fill("A8");
  await button("Review changes").click();
  await button("Apply changes").press("Enter");
  assert.equal(await cell("B7").innerText(), "10");
  assert.equal(await cell("C7").innerText(), "3");
  await button("Close formula trace").click();
  await p.keyboard.press("Control+z");
  assert.equal(await cell("B7").innerText(), "6");
  for (let i = 0; i < 4; i++) await p.keyboard.press("Control+z");
  assert.equal(await cell("A7").innerText(), "");
  await cell("B7").click();
  await p.keyboard.type("=");
  await p.keyboard.insertText(Array(52).fill("A7").join("+"));
  await p.keyboard.press("Enter");
  await cell("A7").click();
  await open("Dependents");
  await open("Dependents");
  assert(
    await panel.evaluate((el) => el.contains(document.activeElement)),
    "reopen and focus an active tool",
  );
  assert.equal(await options.count(), 25);
  await button("Next matches").click();
  assert(
    await panel.evaluate(
      (el) =>
        el.querySelector("li button") === document.activeElement &&
        el.querySelector(".pane-content")!.scrollTop === 0,
    ),
    "focus the first result on the new page",
  );
  await button("Next matches").click();
  assert.equal(await options.count(), 2);
  await p.keyboard.press("Escape");
  assert.equal(await panel.count(), 0);
  await p.keyboard.press("Control+z");
  assert.equal(await cell("B7").innerText(), "");
}
/** Test the authored workbook, inline editor, dependency view and formula bar
 * without changing the Sales data used by the remaining walkthrough. */
export async function exerciseOperators(p: Page) {
  const { cell, edit, button, open } = controls(p);
  const formula = p.getByLabel("Cell value", { exact: true });
  const text = await cell("B2").innerText();
  assert.ok(text && !Number.isFinite(Number(text)));
  await edit("A12", "=+B2");
  assert.equal(await cell("A12").innerText(), text);
  await cell("A12").dblclick();
  const inside = cell("A12").locator("textarea");
  assert.equal(await inside.inputValue(), "=+B2");
  await inside.press("Escape");
  await cell("B2").click();
  await open("Dependents");
  await button("Sales!A12").waitFor();
  await button("Close formula trace").click();
  await edit("B12", "=0^0");
  assert.equal(await cell("B12").innerText(), "#NUM!");
  await cell("B12").click();
  assert.equal(await formula.inputValue(), "=0^0");
  await formula.click();
  await formula.press("Control+a");
  await p.keyboard.type("=0^-2");
  await formula.press("Enter");
  assert.equal(await cell("B12").innerText(), "#DIV/0!");
  await p.keyboard.press("Control+z");
  assert.equal(await cell("B12").innerText(), "#NUM!");
  await p.keyboard.press("Control+z");
  await p.keyboard.press("Control+z");
  for (const label of ["A12", "B12"])
    assert.equal(await cell(label).innerText(), "");
}

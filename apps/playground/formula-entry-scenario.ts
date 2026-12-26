import { exerciseBlankSum } from "./sum-scenario.js";
import assert from "node:assert/strict";
import type { Page } from "playwright";

/** Exercise the blank sheet with direct formula entry and native paste in both editors. */
export async function exerciseFormulaEntry(p: Page) {
  const cell = (at: string) =>
    p.locator(
      'td[data-column="' +
        (at.charCodeAt(0) - 65) +
        '"][data-row="' +
        (Number(at.slice(1)) - 1) +
        '"]',
    );
  const bar = p.getByLabel("Cell value", { exact: true });
  const type = async (target: string, text: string) => {
    await cell(target).click();
    await p.keyboard.type(text);
    await p.keyboard.press("Enter");
  };
  await type("A1", "2");
  await type("A2", "3");
  await exerciseBlankSum(p);
  await type("A3", "=A1+A2");
  assert.equal(await cell("A3").innerText(), "5");
  await cell("A3").dblclick();
  const input = cell("A3").locator("textarea");
  assert.equal(await input.inputValue(), "=A1+A2");
  await p.keyboard.type("*2");
  await p.keyboard.press("Enter");
  assert.equal(await cell("A3").innerText(), "8");
  await cell("A3").click();
  await bar.click();
  await bar.press("Control+a");
  await p.keyboard.type("=SUM(");
  await bar.press("Enter");
  await p.getByText("Invalid formula syntax", { exact: true }).waitFor();
  assert.equal(await bar.inputValue(), "=SUM(");
  assert.equal(await cell("A3").innerText(), "8");
  await p.keyboard.type("A1:A2)");
  await bar.press("Enter");
  assert.equal(await cell("A3").innerText(), "5");
  await type("A2", "4");
  assert.equal(await cell("A3").innerText(), "6");
  await type("A3", "=A3");
  assert.equal(await cell("A3").innerText(), "#CYCLE!");
  await p.keyboard.press("Control+z");
  assert.equal(await cell("A3").innerText(), "6");
  await type("A3", "12");
  assert.equal(await cell("A3").innerText(), "12");
  await p.keyboard.press("Control+z");
  assert.equal(await cell("A3").innerText(), "6");
  await cell("A3").click();
  await cell("A3").press("F2");
  await p.keyboard.press("Control+a");
  await p.keyboard.press("Backspace");
  await p.keyboard.press("Enter");
  assert.equal(await cell("A3").innerText(), "");
  await p.keyboard.press("Control+z");
  assert.equal(await cell("A3").innerText(), "6");
  // Copy plain text in a real browser. This also works over HTTP without
  // exposing navigator.clipboard or granting the page a write permission.
  const copyText = async (text: string) => {
    await p.evaluate((value) => {
      const field = document.createElement("textarea");
      field.id = "fixture-copy";
      field.value = value;
      document.body.append(field);
      field.select();
    }, text);
    await p.keyboard.press("Control+c");
    await p.locator("#fixture-copy").evaluate((node) => node.remove());
  };
  await copyText("=1+2");
  for (const surface of ["cell", "bar"]) {
    await cell("A3").click();
    if (surface === "cell") await cell("A3").press("F2");
    else await bar.click();
    await p.keyboard.press("Control+a");
    await p.keyboard.press("Control+v");
    assert.equal(
      await p.locator(".dattam-syntax").count(),
      0,
      "Pasted text stays literal in the " + surface,
    );
    await p.keyboard.press("Enter");
    assert.equal(await cell("A3").innerText(), "=1+2", surface);
    await cell("A3").click();
    assert.equal(await bar.inputValue(), "'=1+2");
    await p.keyboard.press("Control+z");
    assert.equal(await cell("A3").innerText(), "6");
  }
  // Editing only the suffix must preserve the formula after native text undo.
  for (const surface of ["cell", "bar"]) {
    await cell("A3").click();
    if (surface === "cell") await cell("A3").press("F2");
    else await bar.click();
    await p.keyboard.press("End");
    await p.keyboard.type("9");
    await p.keyboard.press("Control+z");
    await p.keyboard.press("Enter");
    assert.equal(
      await cell("A3").innerText(),
      "6",
      "Undo suffix in " + surface,
    );
  }
  for (const combo of ["Alt+Enter", "Control+Enter", "Shift+Enter"]) {
    await cell("B4").click();
    await p.keyboard.type("=2+");
    await p.keyboard.press(combo);
    assert.equal(await p.locator("td .dattam-syntax").textContent(), "=2+\n");
    await p.keyboard.type("3");
    await p.keyboard.press("Enter");
    assert.equal(await cell("B4").innerText(), "5", combo);
  }
  // Removing the original equals sign must not activate a pasted second one.
  await cell("C4").click();
  await cell("C4").press("F2");
  await p.keyboard.type("=");
  await p.keyboard.press("Control+v");
  await p.keyboard.press("Home");
  await p.keyboard.press("ArrowRight");
  await p.keyboard.press("Backspace");
  await p.keyboard.press("Enter");
  assert.equal(await cell("C4").innerText(), "=1+2", "Deleted original prefix");
  // Returning from rejected Enter still belongs to this native edit.
  await cell("A3").click();
  await cell("A3").press("F2");
  await p.keyboard.type("+");
  await p.keyboard.press("Enter");
  await p.getByText("Invalid formula syntax", { exact: true }).waitFor();
  await p.keyboard.press("Control+z");
  await p.keyboard.press("Enter");
  assert.equal(await cell("A3").innerText(), "6", "Undo after validation");

  await type("D4", "=1+2");
  await cell("D4").click();
  await cell("D4").press("F2");
  await p.keyboard.press("Control+Backspace");
  await p.keyboard.type("3");
  await p.keyboard.press("Enter");
  assert.equal(await cell("D4").innerText(), "4", "Delete word inside formula");

  // The text is identical on each side of these undo boundaries. The
  // replaced equals sign came from two different input methods.
  for (const formula of [false, true]) {
    const at = formula ? "D5" : "C5";
    if (formula) await type(at, "=1+2");
    await cell(at).click();
    await cell(at).press("F2");
    if (formula) {
      await p.keyboard.press("Control+a");
      await p.keyboard.press("Control+v");
    } else {
      await p.keyboard.press("Control+v");
      await p.keyboard.press("Home");
      await p.keyboard.press("Shift+ArrowRight");
      await p.keyboard.type("=");
    }
    await p.keyboard.press("Control+z");
    await p.keyboard.press("Enter");
    assert.equal(
      await cell(at).innerText(),
      formula ? "3" : "=1+2",
      "Undo identical " + at,
    );
  }
  await copyText("A1+A2");
  await cell("B3").click();
  await p.keyboard.type("=");
  await p.keyboard.press("Control+v");
  await p.keyboard.press("Enter");
  assert.equal(await cell("B3").innerText(), "6");
  await type("C3", "=BAD(");
  assert.equal(await cell("C3").locator("textarea").inputValue(), "=BAD(");
  await p.keyboard.press("Escape");
  assert.equal(await cell("C3").innerText(), "");
}

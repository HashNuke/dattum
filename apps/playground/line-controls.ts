import assert from "node:assert/strict";
import type { Page } from "playwright";

/** Exercise the same worksheet controls for row and column insertion and deletion. */
export function controls(p: Page) {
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
  const label = p.getByRole("textbox", { name: "Name box", exact: true });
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

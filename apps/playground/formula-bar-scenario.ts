import assert from "node:assert/strict";
import type { Browser, Page } from "playwright";
import { controls } from "./line-controls.js";
import { alignment } from "./highlight-scenario.js";

/** A compact field must retain newlines and use the same editor in both sizes. */
export async function exerciseFormulaBar(browser: Browser, base: string) {
  for (const width of [1240, 375]) {
    const p = await browser.newPage({
      viewport: { width, height: 800 },
      hasTouch: width < 500,
    });
    p.setDefaultTimeout(4000);
    try {
      await p.goto(new URL("spreadsheet/", base).href);
      const { cell, menu } = controls(p);
      await cell("C2").waitFor();
      await cell("C2").click();
      const value = p.getByLabel("Cell value", { exact: true });
      const size = await value.boundingBox();
      assert(size && size.height <= 33, "Fit the collapsed field in one line");
      assert.equal(
        await value.evaluate((e) => getComputedStyle(e).resize),
        "none",
      );
      await changeSize(p);
      await value.focus();
      await value.press("Tab");
      const expand = p.getByRole("button", { name: "Expand formula bar" });
      assert(
        await expand.evaluate((button) => document.activeElement === button),
      );
      await p.keyboard.press("Enter");
      assert.equal(await value.inputValue(), "2");
      await p.keyboard.press("Space");
      await cell("A3").dblclick();
      const editor = cell("A3").locator("textarea");
      await editor.fill("one");
      await editor.press("Control+Enter");
      await editor.press("End");
      await p.keyboard.type("two");
      await editor.press("Enter");
      await cell("A3").click();
      assert.equal(await value.inputValue(), "one\ntwo");
      assert.match(await expand.innerText(), /2 lines/i);
      await value.focus();
      await value.press("Control+End");
      await value.press("Shift+ArrowLeft");
      await expand.click();
      assert.equal(
        await value.evaluate((e) => document.activeElement === e),
        true,
      );
      assert.equal(
        await value.evaluate((e: HTMLTextAreaElement) => e.selectionStart),
        6,
      );
      await p.keyboard.type("O");
      const bar = p.locator(".dattam-value-bar");
      const action = async (name: string) =>
        (await bar.getByRole("button", { name, exact: true }).boundingBox())!;
      assert.equal(
        Math.round((await action("Apply")).y),
        Math.round((await action("Cancel")).y),
        "Keep Apply and Cancel together",
      );
      assert(
        (await value.boundingBox())!.width >= width * 0.45,
        "Allow space to edit while actions are visible",
      );
      await value.press("Escape");
      assert.equal(await value.inputValue(), "one\ntwo");
      await p
        .getByRole("button", { name: "Collapse formula bar" })
        .press("Enter");
      await value.focus();
      await value.press("Control+End");
      await value.press("Meta+Enter");
      await p.keyboard.insertText("three");
      assert.match(await expand.innerText(), /3 lines/i);
      await value.press("Enter");
      await cell("A3").click();
      assert.equal(await value.inputValue(), "one\ntwo\nthree");
      await menu("View").click();
      await p
        .getByRole("menuitemcheckbox", { name: "Zoom 200%", exact: true })
        .click();
      await cell("G2").click();
      await value.focus();
      await value.press("Control+End");
      await p.keyboard.insertText("+A2".repeat(90));
      await value.press("Control+End");
      const ink = p.locator(".dattam-value-bar .dattam-syntax");
      await ink.waitFor({ state: "visible" });
      await p.waitForFunction(
        () =>
          document.querySelector(".dattam-value-bar textarea")!.scrollLeft > 0,
      );
      await p.waitForFunction(() => {
        const el = document.querySelector(".dattam-value-bar .dattam-syntax")!;
        return el.scrollLeft === el.nextElementSibling!.scrollLeft;
      });
      await alignment(ink);
      await expand.click();
      await p.evaluate(
        () =>
          new Promise<void>((r) =>
            requestAnimationFrame(() => requestAnimationFrame(() => r())),
          ),
      );
      await alignment(ink);
      const atEnd = async () => {
        const scroll = await value.evaluate((e) => ({
          x: e.scrollWidth - e.clientWidth - e.scrollLeft,
          y: e.scrollHeight - e.clientHeight - e.scrollTop,
        }));
        assert(
          scroll.x <= 4 && scroll.y <= 6,
          "Keep the last character in view " + JSON.stringify(scroll),
        );
      };
      await atEnd();
      const collapse = p.getByRole("button", { name: "Collapse formula bar" });
      await collapse.click();
      await atEnd();
      if (width > 500) {
        const resize = async (width: number) => {
          await p.setViewportSize({ width, height: 800 });
          await p.evaluate(
            () =>
              new Promise<void>((r) =>
                requestAnimationFrame(() => requestAnimationFrame(() => r())),
              ),
          );
          await atEnd();
          await alignment(ink);
        };
        await resize(375);
        await resize(width);
        await expand.click();
        await resize(375);
        await resize(width);
        await collapse.click();
      }
      // The leading edge is the active end of a backwards selection.
      await value.evaluate((e: HTMLTextAreaElement) =>
        e.setSelectionRange(0, e.value.length, "backward"),
      );
      await expand.click();
      await collapse.click();
      assert.deepEqual(
        await value.evaluate((e: HTMLTextAreaElement) => [
          e.selectionStart,
          e.selectionDirection,
          e.scrollLeft,
          e.scrollTop,
        ]),
        [0, "backward", 0, 0],
      );
      await value.press("Escape");
      assert.equal(await value.inputValue(), "=E2+E2*F2");
      await cell("A3").click();
      await value.focus();
      await value.press("Control+End");
      await p.keyboard.insertText("\nrow".repeat(12));
      await value.press("Control+End");
      await expand.click();
      await atEnd();
      await collapse.click();
      await atEnd();
      await value.press("Escape");
      assert.equal(await value.inputValue(), "one\ntwo\nthree");
      assert(
        await p.evaluate(
          () => document.documentElement.scrollWidth <= innerWidth,
        ),
      );
    } finally {
      await p.close();
    }
  }
}

/** Works on an imported read-only formula as well as a writable cell. */
export async function changeSize(page: Page) {
  const expand = page.getByRole("button", { name: "Expand formula bar" });
  const value = page.getByLabel("Cell value", { exact: true });
  const before = await value.inputValue();
  const initial = (await value.boundingBox())!.height;
  await expand.click();
  const collapse = page.getByRole("button", { name: "Collapse formula bar" });
  assert.equal(await collapse.getAttribute("aria-expanded"), "true");
  assert((await value.boundingBox())!.height > initial * 2);
  await collapse.click();
  assert.equal((await value.boundingBox())!.height, initial);
  assert.equal(await value.inputValue(), before);
}

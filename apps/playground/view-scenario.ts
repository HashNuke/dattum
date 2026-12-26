import assert from "node:assert/strict";
import type { Browser, Locator } from "playwright";
import { fileAction } from "./starter-scenario.js";
import { controls } from "./line-controls.js";

/** Try the actual React starter, including touch controls and keyboard reversibility. */
export async function exerciseViews(browser: Browser, base: string) {
  for (const touch of [false, true]) {
    const page = await browser.newPage({
      viewport: { width: touch ? 375 : 1240, height: 800 },
      hasTouch: touch,
    });
    const errors: Error[] = [];
    page.on("pageerror", (error) => errors.push(error));
    page.setDefaultTimeout(4000);
    try {
      await page.goto(new URL("spreadsheet/", base).href);
      const { menu, cell } = controls(page),
        view = menu("View");
      const option = (name: string) =>
        page.getByRole("menuitemcheckbox", { name, exact: true });
      const click = (target: Locator) =>
        touch ? target.tap() : target.click();
      async function choose(name: string, checked = false) {
        await click(view);
        const item = option(name);
        assert.equal(
          await item.getAttribute("aria-checked"),
          String(checked),
          name,
        );
        await click(item);
      }
      const grid = page.getByRole("grid");
      const viewport = page.locator(".dattam-viewport");
      const field = page.getByRole("textbox", { name: "Cell value" });
      const inline = page.getByRole("textbox", { name: "Edit cell" });
      const scale = () =>
        grid.evaluate((e) => Number(getComputedStyle(e).zoom));
      await choose("Gridlines", true);
      assert.equal(
        await cell("A2").evaluate((e) =>
          getComputedStyle(e).getPropertyValue("--line").trim(),
        ),
        "transparent",
      );
      await choose("Formula bar", true);
      assert(!(await field.isVisible()));
      await choose("Zoom 75%");
      assert.equal(await scale(), 0.75);
      await click(cell("C2"));
      await page.keyboard.press("F2");
      await inline.fill("4");
      await inline.press("Home");
      await inline.press("F10");
      for (const key of ["ArrowRight", "ArrowRight", "ArrowDown"])
        await page.keyboard.press(key);
      assert.equal(
        await option("Formula bar").getAttribute("aria-disabled"),
        "true",
      );
      await option("Zoom 150%").press("Enter");
      assert.equal(await scale(), 1.5);
      assert.deepEqual(
        await inline.evaluate((el: HTMLTextAreaElement) => [
          el === document.activeElement,
          el.selectionStart,
          el.value,
        ]),
        [true, 0, "4"],
      );
      await inline.press("Enter");
      assert.equal(await cell("E10").innerText(), "$99.00");
      await choose("Zoom 200%");
      assert.equal(await scale(), 2);
      await page.keyboard.press("ArrowRight");
      const active = grid.locator('td[tabindex="0"]');
      assert(
        await active.evaluate((e) => {
          const corner = document.querySelector("th")!.getBoundingClientRect();
          const bounds = e.getBoundingClientRect();
          return (
            bounds.left >= corner.right - 1 && bounds.right <= innerWidth + 1
          );
        }),
        "active cell clear of sticky header at 200%",
      );
      await fileAction(page, "New blank workbook");
      assert.equal(await scale(), 1);
      assert(await field.isVisible());
      assert(!(await page.locator("[data-no-gridlines]").count()));
      await fileAction(page, "Switch to Sales workbook");
      assert.equal(await scale(), 2);
      assert(!(await field.isVisible()));
      assert.equal(await cell("E10").innerText(), "$99.00");
      await grid.locator('td[tabindex="0"]').press("Control+z");
      assert.equal(await cell("E10").innerText(), "$90.00");
      for (const name of ["Zoom 100%", "Gridlines", "Formula bar"]) {
        await view.press("ArrowDown");
        await option(name).press("Enter");
      }
      assert.equal(await scale(), 1);
      assert(await field.isVisible());
      assert(!(await page.locator("[data-no-gridlines]").count()));
      await viewport.evaluate((el) => {
        el.scrollTop = 950;
        el.scrollLeft = 1100;
      });
      await choose("Zoom 125%");
      assert(
        (await viewport.evaluate((el) => el.scrollTop)) > 950,
        "preserve the user's manual scroll",
      );
      await choose("Zoom 100%");
      assert.deepEqual(
        await viewport.evaluate((el) => [el.scrollTop, el.scrollLeft]),
        [950, 1100],
      );
      for (let attempt = 0; attempt < 2; attempt++) {
        await viewport.evaluate((el) => {
          el.scrollTop = 950;
          el.scrollLeft = 1100;
        });
        await click(menu("Go to"));
        await click(menu("Cell A1"));
        assert.deepEqual(
          await viewport.evaluate((el) => [el.scrollTop, el.scrollLeft]),
          [0, 0],
          "Go to must reveal an already selected A1",
        );
      }
      await viewport.evaluate((el) => {
        el.scrollTop = 30;
        el.scrollLeft = 120;
      });
      await click(menu("Go to"));
      await click(menu("Cell A1"));
      assert.deepEqual(
        await viewport.evaluate((el) => [el.scrollTop, el.scrollLeft]),
        [0, 0],
        "A1 must clear sticky headings",
      );
      assert.deepEqual(errors, []);
    } finally {
      await page.close();
    }
  }
}

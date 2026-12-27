import { deferFileRead } from "./local-file-scenario.js";
import assert from "node:assert/strict";
import type { Browser } from "playwright";
import { fileAction } from "./starter-scenario.js";

/** Use the name box and real keyboard focus in both worksheet renderers. */
export async function exerciseNameBox(browser: Browser, base: string) {
  for (const touch of [false, true]) {
    const p = await browser.newPage({
      viewport: { width: touch ? 320 : 1240, height: 760 },
      hasTouch: touch,
    });
    p.setDefaultTimeout(4500);
    const errors: Error[] = [];
    p.on("pageerror", (error) => errors.push(error));
    try {
      await p.goto(new URL("spreadsheet/", base).href);
      const box = p.getByRole("textbox", { name: "Name box", exact: true });
      const field = p.getByLabel("Cell value", { exact: true });
      const focus = async () => {
        if (touch) await box.tap();
        else await box.click();
      };
      async function jump(
        value: string,
        label: string,
        row: number,
        column: number,
      ) {
        await focus();
        await box.fill(value);
        await box.press("Enter");
        const cell = p.locator(
          'td[data-row="' + row + '"][data-column="' + column + '"]:focus',
        );
        await cell.waitFor();
        assert.equal(await box.inputValue(), label);
        assert.equal(await box.count(), 1);
        assert(
          await cell.evaluate((node) => {
            const viewport = node.closest(".dattum-viewport, .sheet-window")!;
            const top = viewport
              .querySelector("thead th")!
              .getBoundingClientRect();
            const rect = node.getBoundingClientRect(),
              frame = viewport.getBoundingClientRect();
            return (
              rect.top >= top.bottom - 1 &&
              rect.left >= top.right - 1 &&
              rect.right <= frame.right + 1 &&
              rect.bottom <= frame.bottom + 1
            );
          }),
          "did not reveal " + value,
        );
      }
      async function invalid() {
        const previous = await box.inputValue();
        const pos = () =>
          p
            .locator(".dattum-viewport, .sheet-window")
            .evaluate((node) => [node.scrollLeft, node.scrollTop]);
        const before = await pos();
        await focus();
        assert(
          await box.evaluate(
            (e: HTMLInputElement) =>
              e.selectionStart === 0 && e.selectionEnd === e.value.length,
          ),
        );
        await box.fill("XFE1");
        await box.press("Enter");
        const alert = p.locator(".dattum-address-error");
        await alert.waitFor();
        assert.match(await alert.innerText(), /XFD1048576/);
        const b = (await alert.boundingBox())!;
        assert(b.x >= 0 && b.x + b.width <= p.viewportSize()!.width);
        assert.equal(await box.inputValue(), "XFE1");
        assert.deepEqual(await pos(), before);
        await box.press("Escape");
        assert.equal(await box.inputValue(), previous);
        assert(await alert.isHidden());
        assert.deepEqual(await pos(), before);
      }
      await jump("c$2", "C2", 1, 2);
      assert.equal(await field.inputValue(), "2");
      await jump("Inventory!$D$6:B3", "B3:D6", 2, 1);
      assert.equal(await p.locator("td[aria-selected=true]").count(), 12);
      await jump("Sales!B1:Z1000", "B1:Z1000", 999, 25);
      await invalid();
      await jump("XFD1048576", "XFD1048576", 1048575, 16383);
      await jump("C3", "C3", 2, 2);
      await p.keyboard.type("19");
      assert(await box.isDisabled());
      await p.keyboard.press("Escape");
      assert(await box.isEnabled());
      await fileAction(p, "New blank workbook");
      await p.getByRole("button", { name: "Add sheet", exact: true }).click();
      await jump("'Sheet 1'!$C$4", "C4", 3, 2);
      await jump("'Sheet 2'!A1", "A1", 0, 0);
      const [picker] = await Promise.all([
        p.waitForEvent("filechooser"),
        fileAction(p, "Open XLSX"),
      ]);
      await picker.setFiles("packages/xlsx/fixtures/stock.xlsx");
      await p.locator(".workspace-import .sheet-window").waitFor();
      assert.equal(
        await p.getByLabel("Go to cell", { exact: true }).count(),
        0,
      );
      // A first click one cell back from a new bottom-right corner must
      // not move the grid under the pointer before the second click.
      await jump("AD101", "AD101", 100, 29);
      const nearCorner = p.locator('td[data-row="99"][data-column="28"]');
      await nearCorner.dblclick();
      await p.locator("td textarea:focus").waitFor();
      assert.equal(await box.inputValue(), "AC100");
      assert(await nearCorner.locator("textarea:focus").count());
      await p.keyboard.press("Escape");
      await jump("Orders!A1:AB50000", "A1:AB50000", 49999, 27);
      await invalid();
      await jump("'Empty'!XFD1048576", "XFD1048576", 1048575, 16383);
      await jump("C5", "C5", 4, 2);
      await invalid();
      await p.keyboard.press("F2");
      await p.locator("td textarea:focus").waitFor();
      await p.keyboard.press("Escape");
      await jump("Stock!C4:A1", "A1:C4", 0, 0);
      assert.equal(await p.locator("td[aria-selected=true]").count(), 12);
      assert.deepEqual(errors, []);
    } finally {
      await p.close();
    }
  }
}

/** A file that finishes opening while the user is entering an address must
 * never redirect the next keystrokes to a cell in a different workbook. */
export async function exerciseAddressImport(browser: Browser, base: string) {
  const page = await browser.newPage();
  page.setDefaultTimeout(4500);
  try {
    await page.goto(new URL("spreadsheet/", base).href);
    for (const [file, prefix] of [
      ["stock", "Inventory!"],
      ["typed-calc", "Orders!"],
    ]) {
      const box = page.getByRole("textbox", { name: "Name box", exact: true });
      const activate = page.getByRole("button", {
        name: "Switch workbook",
        exact: true,
      });
      await deferFileRead(page);
      const [picker] = await Promise.all([
        page.waitForEvent("filechooser"),
        fileAction(page, "Open XLSX"),
      ]);
      await picker.setFiles("packages/xlsx/fixtures/" + file + ".xlsx");
      await page.getByRole("button", { name: "Cancel import" }).waitFor();
      await box.fill(prefix);
      await page.evaluate(() =>
        document.dispatchEvent(new Event("resume-read")),
      );
      await page.getByText(file + ".xlsx is ready.").waitFor();
      assert(await box.evaluate((e) => e.matches(":focus")));
      assert(await activate.isDisabled());
      await page.keyboard.type("B3");
      await page.keyboard.press("Enter");
      await page.locator('td[data-row="2"][data-column="1"]:focus').waitFor();
      assert.equal(await box.inputValue(), "B3");
      assert(await activate.isEnabled());
      await activate.click();
      await page
        .getByRole("button", {
          name: file === "stock" ? "Orders" : "Items",
          exact: true,
        })
        .waitFor();
      assert.equal(await box.inputValue(), "A1");
    }
  } finally {
    await page.close();
  }
}

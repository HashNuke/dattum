import { unzipSync, strFromU8 } from "fflate";
import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import type { Browser } from "playwright";
import { readStoredCell } from "@dattum/core";
import { decodeXlsx } from "../../packages/xlsx/src/import.js";
import { controls } from "./line-controls.js";
import { fileAction } from "./starter-scenario.js";

/** Verify consent, per-document suppression, single-step undo and a fresh file. */
export async function exerciseMerges(browser: Browser, base: string) {
  for (const width of [375, 1240]) {
    const p = await browser.newPage({
      viewport: { width, height: 800 },
      hasTouch: width < 500,
    });
    const errors: Error[] = [];
    p.on("pageerror", (error) => errors.push(error));
    p.setDefaultTimeout(5000);
    try {
      await p.goto(new URL("spreadsheet/", base).href);
      const { menu, cell, action, enter } = controls(p);
      const select = async (a: string, b: string) => {
        await cell(a).click();
        await cell(b).click({ modifiers: ["Shift"] });
      };
      const dialog = p.getByRole("dialog");
      const button = (name: string) =>
        dialog.getByRole("button", { name, exact: true });
      const skip = dialog.getByRole("checkbox", {
        name: /5 minutes.*workbook/,
      });
      const merge = () => action("Merge cells").click();
      const accept = async () => {
        if (width < 500) await button("Merge").tap();
        else await button("Merge").click();
        await dialog.waitFor({ state: "detached" });
      };
      await select("B2", "A2");
      await merge();
      await dialog.waitFor();
      assert.match(await dialog.innerText(), /A2:B2/);
      assert.match(await dialog.innerText(), /1 value/);
      assert(
        await button("Cancel").evaluate((e) => e === document.activeElement),
      );
      assert(!(await skip.isChecked()));
      await skip.check();
      await p.keyboard.press("Escape");
      await dialog.waitFor({ state: "detached" });
      assert.equal(await cell("B2").innerText(), "Tea");
      await menu("Format").click();
      await menu("Merge cells").press("Enter");
      assert(!(await skip.isChecked()));
      await button("Close").click();
      await dialog.waitFor({ state: "detached" });
      if (width < 500) await p.setViewportSize({ width, height: 320 });
      await merge();
      await accept();
      assert.equal(await cell("A2").getAttribute("colspan"), "2");
      assert.equal(await cell("A2").innerText(), "East");
      const status = p.getByRole("status").filter({ hasText: /Merged A2:B2/ });
      await status.waitFor();
      const undo = p.getByRole("button", { name: "Undo merge", exact: true });
      for (const button of [
        undo,
        p.getByRole("button", { name: "Dismiss notification" }),
      ]) {
        await button.scrollIntoViewIfNeeded();
        assert(
          await button.evaluate((e) => {
            const { x, y, width, height } = e.getBoundingClientRect();
            return e.contains(
              document.elementFromPoint(x + width / 2, y + height / 2),
            );
          }),
          "Notice action is covered by the grid",
        );
      }
      if (width < 500) {
        await cell("C2").click();
        await p.getByRole("button", { name: "Expand formula bar" }).click();
        await cell("C2").press("F2");
        const field = cell("C2").locator("textarea");
        await field.waitFor();
        assert(
          await field.evaluate((e) => {
            const { x, y, width, height } = e.getBoundingClientRect();
            return (
              document.activeElement === e &&
              e === document.elementFromPoint(x + width / 2, y + height / 2)
            );
          }),
          "Expanded formula bar left no room for in-cell editing",
        );
        await field.press("Escape");
        await p.getByRole("button", { name: "Collapse formula bar" }).click();
      }
      await undo.click();
      if (width < 500) await p.setViewportSize({ width, height: 800 });
      assert.equal(await cell("B2").innerText(), "Tea");
      await select("C2", "E2");
      await merge();
      assert.match(await dialog.innerText(), /1 formula/);
      assert.match(await dialog.innerText(), /redo/i);
      await skip.check();
      await accept();
      assert.equal(await cell("E10").innerText(), "$81.00");
      await action("Undo").click();
      assert.equal(await cell("E10").innerText(), "$90.00");
      assert.equal(await undo.count(), 0);
      await action("Redo").click();
      assert.equal(await cell("E10").innerText(), "$81.00");
      await action("Undo").click();
      await fileAction(p, "New blank workbook");
      await enter("A1", "1");
      await enter("B1", "2");
      await select("A1", "B1");
      await merge();
      await dialog.waitFor();
      assert(!(await skip.isChecked()));
      await button("Cancel").click();
      await merge();
      await accept();
      await p
        .getByRole("status")
        .filter({ hasText: /Merged A1:B1/ })
        .waitFor();
      await cell("C1").dblclick();
      const input = cell("C1").locator("textarea");
      await input.fill("draft");
      await input.press("ArrowLeft");
      assert.equal(await undo.count(), 0);
      await p.getByRole("button", { name: "Dismiss notification" }).click();
      assert(await input.evaluate((e) => document.activeElement === e));
      assert.equal(await input.inputValue(), "draft");
      assert.equal(
        await input.evaluate((e) => (e as HTMLTextAreaElement).selectionStart),
        4,
      );
      await input.press("Enter");
      await enter("D1", "new");
      await select("C1", "D1");
      await merge();
      await accept();
      await undo.waitFor();
      await enter("A2", "later");
      assert.equal(await undo.count(), 0);
      assert.equal(
        await p.getByRole("button", { name: "Dismiss notification" }).count(),
        0,
      );
      await action("Undo").click();
      assert.equal(await cell("C1").getAttribute("colspan"), "2");
      assert.equal(await cell("A2").innerText(), "");
      await fileAction(p, "Switch to Sales workbook");
      await select("A2", "B2");
      await merge();
      await status.waitFor();
      assert.equal(await dialog.count(), 0);
      assert.equal(await cell("A2").getAttribute("colspan"), "2");
      await p.getByRole("button", { name: "Dismiss notification" }).click();
      await status.waitFor({ state: "hidden" });
      await cell("C3").click();
      await merge();
      await p
        .getByRole("alert")
        .filter({ hasText: /at least two/i })
        .waitFor();
      await p.getByRole("button", { name: "Dismiss notification" }).click();
      assert(await cell("C3").evaluate((e) => document.activeElement === e));
      await merge();
      const alert = p.getByRole("alert").filter({ hasText: /at least two/i });
      await alert.waitFor();
      await p.keyboard.press("Shift+ArrowRight");
      await alert.waitFor({ state: "hidden" });
      if (width > 500) {
        const [file] = await Promise.all([
          p.waitForEvent("download"),
          fileAction(p, "Download XLSX"),
        ]);
        const bytes = await readFile(await file.path());
        // The value reader explicitly omits merged layout. Check the written part independently.
        const xml = strFromU8(unzipSync(bytes)["xl/worksheets/sheet1.xml"]);
        assert(xml.includes('<mergeCell ref="A2:B2"/>'));
        assert(!xml.includes('r="B2"'));
        const data = await decodeXlsx(bytes);
        assert.equal(
          readStoredCell(data.workbook.sheets[0], { row: 1, column: 0 }),
          "East",
        );
        if (process.env.DATTUM_OUTPUT)
          await file.saveAs(process.env.DATTUM_OUTPUT + "/reviewed-merge.xlsx");
        assert.equal(
          readStoredCell(data.workbook.sheets[0], { row: 1, column: 1 }),
          undefined,
        );
      }
      await action("Undo").click();
      assert.equal(await cell("B2").innerText(), "Tea");
      if (width > 500) {
        const [file] = await Promise.all([
          p.waitForEvent("download"),
          fileAction(p, "Download XLSX"),
        ]);
        const bytes = await readFile(await file.path());
        assert(
          !strFromU8(unzipSync(bytes)["xl/worksheets/sheet1.xml"]).includes(
            '<mergeCell ref="A2:B2"/>',
          ),
        );
        assert.equal(
          readStoredCell((await decodeXlsx(bytes)).workbook.sheets[0], {
            row: 1,
            column: 1,
          }),
          "Tea",
        );
        if (process.env.DATTUM_OUTPUT)
          await file.saveAs(process.env.DATTUM_OUTPUT + "/undone-merge.xlsx");
      }
      assert.deepEqual(errors, []);
    } finally {
      await p.close();
    }
  }
}

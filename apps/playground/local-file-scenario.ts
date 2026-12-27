import { changeSize } from "./formula-bar-scenario.js";
import { unzipSync, zipSync, strFromU8, strToU8 } from "fflate";
import { checkWriterDialect } from "../../packages/xlsx/writer-contract.js";
import { inspectSource } from "./inspect-scenario.js";
import { checkImportDensity } from "./import-density.js";
import assert from "node:assert/strict";
import { join } from "node:path";
import { copyFile, readFile } from "node:fs/promises";
import type { Browser, Page } from "playwright";
import { fileAction } from "./starter-scenario.js";
import { controls } from "./line-controls.js";

/** Use the actual picker, worker and downloads with the browser offline. */
export async function exerciseLocalXlsx(browser: Browser, base: string) {
  for (const touch of [false, true]) {
    const page = await browser.newPage({
      viewport: { width: touch ? 375 : 1240, height: 800 },
      hasTouch: touch,
    });
    const errors: Error[] = [];
    page.on("pageerror", (error) => errors.push(error));
    page.setDefaultTimeout(5000);
    try {
      await page.goto(new URL("spreadsheet/", base).href);
      const { menu, cell, enter } = controls(page);
      const button = (name: string) =>
        page.getByRole("button", { name, exact: true });
      const original = "packages/xlsx/fixtures/stock.xlsx";
      const field = page.getByLabel("Cell value", { exact: true });
      const open = async (
        input: string | { name: string; mimeType: string; buffer: Buffer },
      ) => {
        const [picker] = await Promise.all([
          page.waitForEvent("filechooser"),
          fileAction(page, "Open XLSX"),
        ]);
        await picker.setFiles(input);
      };
      const download = async (action: () => Promise<unknown>) => {
        const [file] = await Promise.all([
          page.waitForEvent("download"),
          action(),
        ]);
        return file.path();
      };
      await enter("C2", "4");
      const authored = await download(() => fileAction(page, "Download XLSX"));
      const requests: string[] = [];
      page.on("request", (r) => {
        if (/^https?:/.test(r.url())) requests.push(r.url());
      });
      await page.context().setOffline(true);
      checkWriterDialect(await readFile(authored), "transitional");
      const starter = await download(async () => {
        await menu("File").click();
        await menu("Download Strict XLSX").press("Enter");
      });
      checkWriterDialect(await readFile(starter), "strict");
      if (!touch && process.env.DATTAM_OUTPUT)
        await copyFile(
          starter,
          join(process.env.DATTAM_OUTPUT, "starter-strict.xlsx"),
        );
      await open({
        name: "broken.xlsx",
        mimeType: "application/octet-stream",
        buffer: Buffer.from("broken"),
      });
      await page.getByText(/Expected an unencrypted/).waitFor();
      assert.equal(await cell("E10").innerText(), "$99.00");
      await button("Dismiss").press("Enter");
      assert(await cell("C3").evaluate((el) => el === document.activeElement));

      if (!touch) await pendingImport(page, open);
      await open(original);
      await button("Orders").click();
      await page.getByRole("grid", { name: "Orders", exact: true }).waitFor();
      await checkImportDensity(page, touch);
      await checkExpandedSelection(page);
      assert(!(await page.getByRole("toolbar").count()));
      await menu("File").click();
      assert(!(await menu("Download XLSX").count()));
      assert(!(await menu("Download Strict XLSX").count()));
      await page.keyboard.press("Escape");
      await page.keyboard.press("Escape");
      const handle = page.getByLabel("Resize column B", { exact: true });
      const width = async () => (await cell("B2").boundingBox())!.width;
      const before = await width();
      await handle.press("ArrowRight");
      const wider = await width();
      assert(wider > before);
      await cell("C2").dblclick();
      assert((await field.isEditable()) === false);
      assert.equal(await field.inputValue(), "=B2*2");
      await changeSize(page);
      assert.equal(await page.locator("td textarea").count(), 0);
      await cell("B2").dblclick();
      const inline = page.locator("td textarea");
      await inline.fill("oops");
      await inline.press("Enter");
      await page.getByRole("alert").waitFor();
      assert.equal(await inline.inputValue(), "oops");
      assert(await button("Stock").isDisabled());
      await inline.fill("17");
      await inline.press("Enter");
      assert.equal(await cell("B2").innerText(), "17");
      await button("Undo").press("Enter");
      assert(
        await page
          .locator("td[tabindex='0']")
          .evaluate((el) => el === document.activeElement),
      );
      assert.equal(await cell("B2").innerText(), "5");
      await button("Redo").press("Enter");
      assert(
        await page
          .locator("td[tabindex='0']")
          .evaluate((el) => el === document.activeElement),
      );
      assert.equal(await cell("B2").innerText(), "17");
      await fileAction(page, "Import details and downloads");
      const dialog = page.getByRole("dialog", { name: "Import details" });
      await dialog.waitFor();
      assert((await dialog.getByText(/original/i).count()) > 0);
      const source = await download(() => button("Download original").click());
      assert.deepEqual(await readFile(source), await readFile(original));
      await button("Download data-only copy").click();
      await dialog.getByText(/Styles, drawings/).waitFor();
      const strict = dialog.getByRole("radio", { name: "Strict", exact: true });
      const normal = dialog.getByRole("radio", {
        name: "Transitional",
        exact: true,
      });
      assert(await normal.isChecked());
      await strict.check();
      await dialog.getByText(/Converts Transitional to Strict/).waitFor();
      await button("Keep editing").press("Enter");
      assert(
        await button("Download data-only copy").evaluate(
          (el) => el === document.activeElement,
        ),
      );
      assert(!(await button("Confirm download").count()));
      await button("Download data-only copy").click();
      assert(await normal.isChecked());
      await normal.press("ArrowRight");
      assert(await strict.isChecked());
      assert(
        await dialog.evaluate(
          (el) =>
            el.getBoundingClientRect().left >= 8 &&
            el.getBoundingClientRect().right <= window.innerWidth - 8 &&
            el.getBoundingClientRect().top >= 8 &&
            el.getBoundingClientRect().bottom <= window.innerHeight - 8,
        ),
        "Copy dialog stays within the viewport",
      );
      assert(
        await dialog.evaluate((el) => el.scrollWidth <= el.clientWidth + 1),
      );
      const strictCopy = await download(() =>
        button("Confirm download").press("Enter"),
      );
      checkWriterDialect(await readFile(strictCopy), "strict");
      if (!touch && process.env.DATTAM_OUTPUT)
        await copyFile(
          strictCopy,
          join(process.env.DATTAM_OUTPUT, "stock-strict.xlsx"),
        );
      await button("Download data-only copy").click();
      assert(await normal.isChecked());
      const copy = await download(() => button("Confirm download").click());
      checkWriterDialect(await readFile(copy), "transitional");
      if (!touch && process.env.DATTAM_OUTPUT)
        await copyFile(
          copy,
          join(process.env.DATTAM_OUTPUT, "workspace-copy.xlsx"),
        );
      await page.keyboard.press("Escape");
      await dialog.waitFor({ state: "detached" });
      await open({
        name: "stock.xlsx",
        mimeType: "application/octet-stream",
        buffer: await readFile(copy),
      });
      await page
        .getByRole("main", { name: "stock.xlsx (2)", exact: true })
        .waitFor();
      await button("Orders").click();
      assert.equal(await cell("B2").innerText(), "17");
      assert(await button("Undo").isDisabled());
      assert.equal(await width(), before);
      await fileAction(page, "Switch to stock.xlsx");
      assert.equal(await button("Orders").getAttribute("aria-pressed"), "true");
      assert(!(await button("Undo").isDisabled()));
      assert.equal(await width(), wider);
      await cell("B2").dblclick();
      await inline.fill("18");
      await page.keyboard.press("F10");
      assert(
        await menu("File").evaluate((el) => el === document.activeElement),
      );
      await page.keyboard.press("ArrowDown");
      await menu("Switch to Sales workbook").click();
      await fileAction(page, "Switch to stock.xlsx");
      assert.equal(await field.inputValue(), "18");
      assert(await field.evaluate((el) => el === document.activeElement));
      await fileAction(page, "All playgrounds");
      await page.locator("main a").first().click();
      assert.equal(await field.inputValue(), "18");
      assert(await field.evaluate((el) => el === document.activeElement));
      await page.keyboard.press("Escape");
      page.once("dialog", (d) => d.dismiss());
      await fileAction(page, "Close workbook");
      assert.equal(await cell("B2").innerText(), "17");
      page.once("dialog", (d) => d.accept());
      await fileAction(page, "Close workbook");
      await page.getByRole("main", { name: "Sales workbook" }).waitFor();
      assert.equal(await cell("E10").innerText(), "$99.00");
      await open("packages/xlsx/fixtures/dialect-strict.xlsx");
      await page
        .getByRole("main", { name: "dialect-strict.xlsx", exact: true })
        .waitFor();
      assert.equal(await cell("A1").innerText(), "Coffee");
      assert.equal(await cell("E1").innerText(), "12.50%");
      await fileAction(page, "Import details and downloads");
      const sourceInfo = dialog.getByRole("group", { name: "Source workbook" });
      await sourceInfo.getByText("XLSX Strict", { exact: true }).waitFor();
      await sourceInfo.getByText("4 source parts", { exact: true }).click();
      await inspectSource(page);
      assert.match(await sourceInfo.innerText(), /xl\/worksheets\/sheet1.xml/);
      assert(
        await dialog.evaluate((el) => el.scrollWidth <= el.clientWidth + 1),
      );
      await button("Close").click();
      page.once("dialog", (d) => d.accept());
      await fileAction(page, "Close workbook");
      await page.getByRole("main", { name: "Sales workbook" }).waitFor();
      const originalPivot = await readFile(
        "packages/xlsx/fixtures/pivot-strict.xlsx",
      );
      const pivotFile = touch ? spacedPivot(originalPivot) : originalPivot;
      await open({
        name: "pivot-strict.xlsx",
        mimeType: "application/octet-stream",
        buffer: pivotFile,
      });
      await page
        .getByRole("main", { name: "pivot-strict.xlsx", exact: true })
        .waitFor();
      if (touch)
        assert.equal(
          await button("1 · Stock Report").innerText(),
          "1 · Stock  Report",
        );
      await button(touch ? "2 · Stock Report" : "Summary").click();
      assert.equal(await cell("D5").innerText(), "40.5");
      await fileAction(page, "Import details and downloads");
      await sourceInfo.getByText("XLSX Strict", { exact: true }).waitFor();
      await sourceInfo
        .getByText("1 PivotTable", { exact: true })
        .press("Enter");
      const text = await sourceInfo.innerText();
      if (touch) {
        assert(text.includes("'Stock  Report'!A1:E5"), text);
        assert(text.includes("Sum of Total  amount"), text);
        assert(text.includes("Rows · Order type"), text);
        assert(text.includes("Columns · Order  type"), text);
      } else {
        assert.match(text, /Sales!A1:E5/);
        assert.match(text, /Sum of Amount/);
      }
      await sourceInfo.getByText("6 source parts", { exact: true }).click();
      const cache = sourceInfo.getByRole("listitem").filter({
        has: page.getByText("xl/pivotCache/pivotCacheDefinition1.xml", {
          exact: true,
        }),
      });
      const sources = await cache.allInnerTexts();
      assert(
        sources.some(
          (t) =>
            t.includes("xl/workbook.xml") &&
            t.includes("xl/pivotTables/pivotTable1.xml"),
        ),
      );
      assert(
        await dialog.evaluate((el) => el.scrollWidth <= el.clientWidth + 1),
      );
      assert(await button("Download data-only copy").isDisabled());
      const pivotCopy = await download(() =>
        button("Download original").click(),
      );
      assert.deepEqual(await readFile(pivotCopy), pivotFile);
      await button("Close").click();
      page.once("dialog", (d) => d.accept());
      await fileAction(page, "Close workbook");
      await page.getByRole("main", { name: "Sales workbook" }).waitFor();
      await open({
        name: "reopen.xlsx",
        mimeType: "application/octet-stream",
        buffer: await readFile(strictCopy),
      });
      await button("Orders").click();
      assert.equal(await cell("B2").innerText(), "17");
      await fileAction(page, "Import details and downloads");
      await sourceInfo.getByText("XLSX Strict", { exact: true }).waitFor();
      await button("Close").click();
      page.once("dialog", (d) => d.accept());
      await fileAction(page, "Close workbook");
      await fileAction(page, "New blank workbook");
      await enter("A1", "Strict blank");
      const blank = await download(() =>
        fileAction(page, "Download Strict XLSX"),
      );
      checkWriterDialect(await readFile(blank), "strict");
      if (!touch && process.env.DATTAM_OUTPUT)
        await copyFile(
          blank,
          join(process.env.DATTAM_OUTPUT, "blank-strict.xlsx"),
        );
      page.once("dialog", (d) => d.accept());
      await fileAction(page, "Close workbook");
      if (!touch) await additionalImports(page, authored);
      assert.deepEqual(requests, [], "workbook operations must stay local");
      assert.deepEqual(errors, []);
    } finally {
      await page.close();
    }
  }
}

async function additionalImports(page: Page, authored: string) {
  const { cell } = controls(page);
  const button = (name: string) =>
    page.getByRole("button", { name, exact: true });
  const open = async (file: string) => {
    const [picker] = await Promise.all([
      page.waitForEvent("filechooser"),
      fileAction(page, "Open XLSX"),
    ]);
    await picker.setFiles(file);
  };
  await open("packages/xlsx/fixtures/formulas.xlsx");
  await button("Stock").waitFor();
  await fileAction(page, "Import details and downloads");
  assert(await button("Download data-only copy").isDisabled());
  assert(await page.getByText(/cannot make a data-only copy/i).count());
  await page.keyboard.press("Escape");
  await open("packages/xlsx/fixtures/typed-calc.xlsx");
  await button("Items").waitFor();
  assert.equal(await cell("A1").innerText(), "Café");
  assert.equal(await cell("C2").innerText(), "12");
  await button("Spare").click();
  const address = page.getByLabel("Go to cell", { exact: true });
  for (const at of ["Z50000", "XFD1048576"]) {
    await address.fill(at);
    await address.press("Enter");
    const td = page.locator("td[tabindex='0']");
    await td.waitFor();
    assert.equal(await page.locator(".formula-bar strong").innerText(), at);
    assert((await page.locator("tbody td").count()) < 650);
    assert.equal(
      (await page.locator("thead th").first().boundingBox())!.width,
      at === "Z50000" ? 60 : 76,
    );
    const corner = await page.locator("thead th").first().boundingBox();
    const bounds = await td.boundingBox();
    assert(
      bounds!.x >= corner!.x + corner!.width - 1 &&
        bounds!.y >= corner!.y + corner!.height - 1,
    );
    for (const returning of [false, true]) {
      if (returning) {
        await fileAction(page, "Switch to Sales workbook");
        await fileAction(page, "Switch to typed-calc.xlsx");
        await td.waitFor();
      }
      assert(await td.evaluate((el) => el === document.activeElement));
      const overflow = await td.evaluate((el) => {
        const cell = el.getBoundingClientRect();
        const viewport = el.closest(".sheet-window")!.getBoundingClientRect();
        return Math.max(
          cell.bottom - viewport.bottom,
          cell.right - viewport.right,
        );
      });
      assert(
        overflow <= 1,
        at + " extends " + overflow + " pixels outside the worksheet",
      );
    }
  }
  await open(authored);
  await button("Sales").waitFor();
  await cell("E2").click();
  const field = page.getByLabel("Cell value", { exact: true });
  assert.equal(await field.inputValue(), "=C2*D2");
  assert(!(await field.isEditable()));
  await fileAction(page, "Switch to Sales workbook");
  assert.equal(await cell("E10").innerText(), "$99.00");
}

/** Pause just the selected File's read. Keep native events and the real codec. */
async function pendingImport(
  page: Page,
  open: (input: string) => Promise<void>,
) {
  const { cell } = controls(page);
  const button = (name: string) =>
    page.getByRole("button", { name, exact: true });
  const defer = async () => {
    await deferFileRead(page);
    await open("packages/xlsx/fixtures/typed-calc.xlsx");
    await button("Cancel import").waitFor();
  };
  const resume = () =>
    page.evaluate(() => document.dispatchEvent(new Event("resume-read")));
  await defer();
  await button("Cancel import").click();
  await resume();
  await page.getByText("Import cancelled.").waitFor();
  await button("Dismiss").click();
  await defer();
  await cell("C2").dblclick();
  const inline = page.locator("td textarea");
  await inline.fill("42");
  await inline.press("ArrowLeft");
  await resume();
  await page.getByText("typed-calc.xlsx is ready.").waitFor();
  assert(await inline.evaluate((el) => el === document.activeElement));
  assert.equal(
    await inline.evaluate((el) => (el as HTMLTextAreaElement).selectionStart),
    1,
  );
  await button("Switch workbook").click();
  await button("Items").waitFor();
  page.once("dialog", (d) => d.accept());
  await fileAction(page, "Close workbook");
  const draft = page.getByLabel("Cell value", { exact: true });
  assert.equal(await draft.inputValue(), "42");
  assert(await draft.evaluate((el) => el === document.activeElement));
  await draft.press("Escape");
  assert.equal(await cell("E10").innerText(), "$99.00");
  await defer();
  const { menu } = controls(page);
  await menu("Data").click();
  await menu("Sort and filter").click();
  await button("Open list").click();
  const list = page.getByRole("grid", { name: "Filtered records" });
  await list.locator("tbody tr").first().locator("td").nth(2).dblclick();
  const edit = list.getByLabel("Edit cell");
  await edit.fill("34");
  assert(await button("Back to sheet").isDisabled());
  await resume();
  await page.getByText("typed-calc.xlsx is ready.").waitFor();
  assert(await button("Switch workbook").isDisabled());
  assert.equal(await edit.inputValue(), "34");
  assert(await edit.evaluate((el) => el === document.activeElement));
  await button("Dismiss").click();
  assert(await edit.evaluate((el) => el === document.activeElement));
  await edit.press("Escape");
  await button("Back to sheet").click();
  await fileAction(page, "Switch to typed-calc.xlsx");
  await button("Items").waitFor();
  page.once("dialog", (d) => d.accept());
  await fileAction(page, "Close workbook");
  await defer();
  await cell("C2").click();
  await menu("Edit").click();
  await menu("Delete rows").click();
  const dialog = page.getByRole("dialog", { name: "Delete row 2?" });
  await dialog.waitFor();
  await resume();
  await page
    .locator(".worksheet-notice")
    .getByText("typed-calc.xlsx is ready.")
    .waitFor();
  await dialog.getByRole("button", { name: "Delete", exact: true }).click();
  await dialog.waitFor({ state: "detached" });
  assert.equal(await cell("B2").innerText(), "Coffee");
  await controls(page).action("Undo").click();
  await button("Switch workbook").click();
  await button("Items").waitFor();
  page.once("dialog", (d) => d.accept());
  await fileAction(page, "Close workbook");
  assert.equal(await cell("E10").innerText(), "$99.00");
}

// A second real package makes collapsed whitespace visible in the browser.
// The two sheet names and the two dimensions differ only in spacing.
function spacedPivot(original: Buffer) {
  const parts = unzipSync(original);
  for (const [name, bytes] of Object.entries(parts)) {
    if (name.startsWith("xl/") && name.endsWith(".xml"))
      parts[name] = strToU8(
        strFromU8(bytes)
          .replaceAll("Sales", "Stock  Report")
          .replaceAll("Summary", "Stock Report")
          .replaceAll("Amount", "Total  amount")
          .replaceAll("Region", "Order type")
          .replaceAll("Product", "Order  type"),
      );
  }
  return Buffer.from(zipSync(parts));
}

/** Expanding must not push a focused imported cell below its viewport. */
async function checkExpandedSelection(page: Page) {
  const viewport = page.locator(".sheet-window");
  const row = await viewport.evaluate((el) => {
    const limit = el.getBoundingClientRect().top + el.clientHeight;
    return Array.from(el.querySelectorAll<HTMLElement>('td[data-column="1"]'))
      .filter((c) => c.getBoundingClientRect().bottom <= limit)
      .at(-1)?.dataset.row;
  });
  assert(row);
  const target = viewport.locator(
    'td[data-column="1"][data-row="' + row + '"]',
  );
  const expand = page.getByRole("button", { name: "Expand formula bar" });
  const collapse = page.getByRole("button", { name: "Collapse formula bar" });
  const settle = () =>
    page.evaluate(
      () =>
        new Promise<void>((r) =>
          requestAnimationFrame(() => requestAnimationFrame(() => r())),
        ),
    );
  for (const edit of [false, true]) {
    if (edit) await target.dblclick();
    else await target.click();
    await expand.click();
    await settle();
    const focused = edit ? target.locator("textarea") : target;
    assert(await focused.evaluate((el) => document.activeElement === el));
    assert(
      await target.evaluate((el) => {
        const view = el.closest(".sheet-window")!;
        return (
          el.getBoundingClientRect().bottom <=
          view.getBoundingClientRect().top + view.clientHeight + 1
        );
      }),
      "The active cell should remain visible after expansion",
    );
    if (edit) await focused.press("Escape");
    await collapse.click();
    await viewport.evaluate((el) => {
      el.scrollTop = 0;
    });
    await settle();
  }
  await controls(page).cell("B2").click();
  await viewport.evaluate((el) => {
    el.scrollTop = el.scrollHeight;
  });
  await settle();
  const prior = await viewport.evaluate((el) => el.scrollTop);
  await expand.click();
  await settle();
  assert((await viewport.evaluate((el) => el.scrollTop)) >= prior - 1);
  await collapse.click();
  await viewport.evaluate((el) => {
    el.scrollTop = 0;
  });
  await settle();
}

/** Hold the next real file read until the browser test dispatches resume-read. */
export async function deferFileRead(page: Page) {
  await page.locator("input[type=file]").evaluate((element) => {
    const input = element as HTMLInputElement;
    input.addEventListener(
      "change",
      () => {
        const file = input.files![0];
        const gate = new Promise<void>((resolve) => {
          document.addEventListener("resume-read", () => resolve(), {
            once: true,
          });
        });
        file.arrayBuffer = async () => {
          await gate;
          return Blob.prototype.arrayBuffer.call(file);
        };
      },
      { capture: true, once: true },
    );
  });
}

import { exercisePreservedRanges } from "./preserved-range-scenario.js";
import { exerciseWorksheetRanges } from "./worksheet-range-scenario.js";
import { exercisePreservationBenchmark } from "./preserve-benchmark-scenario.js";
import { exerciseZip64 } from "./zip64-scenario.js";
import { exerciseShared } from "./shared-scenario.js";
import { exerciseOpening } from "./opening-scenario.js";
import {
  exerciseApprovedDownloads,
  exerciseHiddenFailure,
} from "./approved-download-scenario.js";
import { exerciseHiddenOutput } from "./hidden-output-scenario.js";
import { exerciseHidden } from "./hidden-scenario.js";
import {
  exerciseVisibility,
  exerciseFileVisibility,
} from "./visibility-scenario.js";
import { exercisePreservation } from "./preserve-scenario.js";
import { exerciseOffice } from "./office-scenario.js";
import { exerciseCompatibility } from "./compatibility-scenario.js";
import { exerciseRecovery } from "./recovery-scenario.js";
import { exerciseNameBox, exerciseAddressImport } from "./name-scenario.js";
import { exerciseAutoSumWarnings } from "./sum-scenario.js";
import { exerciseMerges } from "./merge-scenario.js";
import { exerciseSheets } from "./sheet-scenario.js";
import { exerciseFormulaBar } from "./formula-bar-scenario.js";
import { exerciseWorkbooks } from "./journey-scenario.js";
import { exerciseDeveloperRoutes } from "./developer-scenario.js";
import { exerciseConditionalFormatting } from "./conditional-scenario.js";
import { exerciseChanges } from "./change-scenario.js";
import { exerciseClipboardAndJump } from "./clipboard-jump-scenario.js";
import { exerciseLocalXlsx } from "./local-file-scenario.js";
import { exerciseViews } from "./view-scenario.js";
import { exerciseToolbar } from "./toolbar-scenario.js";
import { exerciseTouchRows } from "./row-scenario.js";
import { phoneNumbers } from "./number-scenario.js";
import { phoneFonts } from "./font-scenario.js";
import { exerciseStarter, fileAction } from "./starter-scenario.js";
import { exerciseTasks } from "./task-scenario.js";
import assert from "node:assert/strict";
import { chromium } from "playwright";
import { preview } from "vite";
const server = await preview({
  root: "apps/playground",
  preview: { host: "127.0.0.1", port: 43137 },
});
try {
  const browser = await chromium.launch({
    executablePath: process.env.DATTUM_CHROMIUM,
  });
  try {
    const p = await browser.newPage();
    p.setDefaultTimeout(2500);
    const errors: Error[] = [];
    p.on("pageerror", (e) => errors.push(e));
    const base = process.env.DATTUM_URL ?? server.resolvedUrls!.local[0];
    await exerciseLocalXlsx(browser, base);
    await exerciseRecovery(browser, base);
    await exerciseCompatibility(browser, base);
    await exerciseOffice(browser, base);
    await exercisePreservation(browser, base);
    await exerciseZip64(browser, base);
    await exerciseShared(browser, base);
    await exerciseOpening(browser, base);
    await exerciseWorksheetRanges(browser, base);
    await exercisePreservedRanges(browser, base);
    await exerciseHidden(browser, base);
    await exerciseVisibility(browser, base);
    await exerciseHiddenOutput(browser, base);
    await exerciseApprovedDownloads(browser, base);
    await exerciseHiddenFailure(browser, base);
    await exerciseFileVisibility(browser, base);
    await exercisePreservationBenchmark(browser, base, 200, "formulas", true);
    await exerciseClipboardAndJump(browser, base);
    await exerciseChanges(browser, base);
    await exerciseConditionalFormatting(browser, base);
    await exerciseDeveloperRoutes(browser, base);
    await exerciseWorkbooks(browser, base);
    await exerciseTouchRows(browser, base);
    await exerciseToolbar(browser, base);
    await exerciseFormulaBar(browser, base);
    await exerciseMerges(browser, base);
    await exerciseAutoSumWarnings(browser, base);
    await exerciseSheets(browser, base);
    await exerciseNameBox(browser, base);
    await exerciseAddressImport(browser, base);
    await exerciseViews(browser, base);
    await p.goto(base);
    const links = p.locator("main a");
    await links.first().waitFor();
    const paths = await links.evaluateAll((a) =>
      a.map((el) => el.getAttribute("href")),
    );
    assert.equal(paths[0], "/spreadsheet/");
    assert.equal(new Set(paths).size, 15);
    await links.first().focus();
    await p.keyboard.press("Enter");
    const cell = p.locator("tbody td").first();
    await cell.waitFor();
    async function noHeader() {
      assert.equal(
        await p.getByRole("main", { name: "Sales workbook" }).count(),
        1,
      );
      assert.equal(await p.locator("header, .workbook-picker").count(), 0);
      assert.equal(
        await p
          .getByRole("combobox", { name: "Workbook", exact: true })
          .count(),
        0,
      );
      assert.equal(
        await p
          .locator(".dattum-tabs")
          .evaluate((el) => Math.round(el.getBoundingClientRect().top)),
        0,
      );
    }
    const showGuide = async () => {
      await p.getByRole("menuitem", { name: "Go to", exact: true }).click();
      await p
        .getByRole("menuitem", { name: "Show steps", exact: true })
        .press("Enter");
      await p.getByRole("dialog", { name: "Spreadsheet steps" }).waitFor();
    };
    await noHeader();
    await exerciseStarter(p);
    assert.equal(await cell.innerText(), "");
    assert.equal(await p.getByText("State inspector").count(), 0);
    const steps = p.getByRole("button", { name: "Show steps", exact: true });
    await showGuide();
    await p.getByText(/B2 contains Coffee/).waitFor();
    await p.keyboard.press("Escape");
    assert.equal(await p.getByRole("dialog").count(), 0);
    assert.equal(await cell.innerText(), "");
    await cell.click();
    for (const name of ["Tea", "Coffee"]) {
      await p.keyboard.type(name);
      await p.keyboard.press("Enter");
    }
    await cell.click();
    await p.keyboard.press("Shift+ArrowDown");
    // Native clipboard events work on HTTP even when navigator.clipboard is unavailable.
    const clipboard = await p.locator("td:focus").evaluate((td) => {
      const data = new DataTransfer();
      const e = new ClipboardEvent("copy", {
        clipboardData: data,
        bubbles: true,
        cancelable: true,
      });
      td.dispatchEvent(e);
      return data.getData("text/plain");
    });
    assert.equal(clipboard, "Tea\r\nCoffee");
    const destination = p.locator("td").nth(1);
    const paste = () =>
      destination.evaluate((td, text) => {
        const data = new DataTransfer();
        data.setData("text/plain", text);
        td.dispatchEvent(
          new ClipboardEvent("paste", {
            clipboardData: data,
            bubbles: true,
            cancelable: true,
          }),
        );
      }, clipboard);
    await destination.click();
    await paste();
    await p.getByRole("button", { name: "Cancel", exact: true }).click();
    assert.equal(await destination.innerText(), "");
    await paste();
    await p.getByRole("button", { name: "Confirm paste" }).click();
    const last = p.locator("tbody tr").nth(1).locator("td").nth(1);
    assert.equal(await last.innerText(), "Coffee");
    await p.keyboard.press("Control+z");
    assert.equal(await destination.innerText(), "");
    assert.equal(await last.innerText(), "");
    await p.keyboard.press("Control+y");
    assert.equal(await destination.innerText(), "Tea");
    assert.equal(await last.innerText(), "Coffee");
    // Start the independent sizing and menu checks with a fresh document.
    await p.reload();
    await fileAction(p, "New blank workbook");
    await cell.waitFor();
    // The tooltip alone cannot prove that the rendered grid follows the pointer.
    for (const axis of ["column", "row"] as const) {
      const horizontal = axis === "column";
      const handle = p.getByRole("separator", {
        name: horizontal ? "Resize column A" : "Resize row 1",
        exact: true,
      });
      const dimension = horizontal ? "width" : "height";
      const size = async () => (await cell.boundingBox())![dimension];
      const next = p
        .locator("tbody tr")
        .nth(horizontal ? 0 : 1)
        .locator("td")
        .nth(horizontal ? 1 : 0);
      const offset = async () =>
        (await next.boundingBox())![horizontal ? "x" : "y"];
      const before = await size(),
        start = await offset();
      async function resize(delta: number) {
        await handle.hover();
        const rect = (await handle.boundingBox())!;
        assert(rect[dimension] >= 8);
        const x = rect.x + rect.width / 2,
          y = rect.y + rect.height / 2;
        await p.mouse.down();
        await p.mouse.move(
          x + (horizontal ? delta : 0),
          y + (horizontal ? 0 : delta),
          { steps: 5 },
        );
        await p.evaluate(
          () =>
            new Promise((r) =>
              requestAnimationFrame(() => requestAnimationFrame(() => r(null))),
            ),
        );
        assert.equal(await size(), before + delta);
        assert.equal(await offset(), start + delta);
        assert.equal(
          await handle.evaluate(
            (el, dim) => getComputedStyle(el, "::after").getPropertyValue(dim),
            dimension,
          ),
          "2px",
        );
      }
      await resize(40);
      await p.keyboard.press("Escape");
      await p.mouse.up();
      assert.equal(await size(), before);
      await resize(24);
      await p.mouse.up();
      assert.equal(await size(), before + 24);
      await handle.press("Home");
      assert.equal(await size(), before);
    }
    const inline = p.locator("td textarea:focus");
    const top = p.getByLabel("Cell value");
    await cell.dblclick();
    await inline.fill("Tea");
    const geometry = await cell.evaluate((td) => {
      const editor = td.querySelector("textarea")!;
      const box = td.getBoundingClientRect(),
        inside = editor.getBoundingClientRect(),
        style = getComputedStyle(editor);
      return {
        delta: [
          inside.left - box.left,
          inside.top - box.top,
          box.right - inside.right,
          box.bottom - inside.bottom,
        ],
        start: style.paddingInlineStart,
        expected: getComputedStyle(td).paddingInlineStart,
        offset: parseFloat(style.paddingTop),
        center: (box.height - parseFloat(style.lineHeight)) / 2,
      };
    });
    assert.deepEqual(geometry.delta, [0, 0, 0, 0]);
    assert.equal(geometry.start, geometry.expected);
    assert(Math.abs(geometry.offset - geometry.center) < 1);
    assert.equal(await top.inputValue(), "Tea");
    await p.keyboard.press("Enter");
    assert.equal(await cell.innerText(), "Tea");
    const active = () => p.locator('tbody td[tabindex="0"]');
    assert.equal(await active().getAttribute("data-row"), "1");
    await cell.dblclick();
    await p.keyboard.press("End");
    await p.keyboard.type(" cup");
    assert.equal(await inline.inputValue(), "Tea cup");
    await p.keyboard.press("Escape");
    assert.equal(await cell.innerText(), "Tea");
    await p.keyboard.type("Coffee");
    await p.keyboard.press("Tab");
    assert.equal(await cell.innerText(), "Coffee");
    assert.equal(await active().getAttribute("data-column"), "1");
    await cell.click();
    await p.keyboard.press("F2");
    await p.keyboard.press("End");
    await p.keyboard.press("Alt+Enter");
    await p.keyboard.type("Hot");
    assert.equal(await inline.inputValue(), "Coffee\nHot");
    await p.locator("tbody td").nth(1).click();
    await cell.click();
    await p.keyboard.press("F2");
    assert.equal(await inline.inputValue(), "Coffee\nHot");
    await p.keyboard.press("Escape");
    await top.fill("");
    await top.press("Enter");
    await cell.click();
    await p.keyboard.press("Enter");
    await inline.fill("My sheet");
    await p.keyboard.press("Enter");
    await p.getByText("My sheet", { exact: true }).first().waitFor();
    const item = (name: string) =>
      p.getByRole("menuitem", { name, exact: true });
    await cell.click();
    await p.keyboard.press("F10");
    await p.keyboard.press("ArrowDown");
    await p.getByRole("menu").waitFor();
    await p.keyboard.press("Escape");
    await p.keyboard.press("Escape");
    await p.evaluate(() =>
      Object.defineProperty(navigator, "clipboard", {
        value: undefined,
        configurable: true,
      }),
    );
    await cell.click({ button: "right" });
    await item("Paste").click();
    await p.getByText(/Clipboard unavailable/).waitFor();
    await p.evaluate(() => {
      let text = "";
      Object.defineProperty(navigator, "clipboard", {
        configurable: true,
        value: {
          async writeText(s: string) {
            text = s;
          },
          async readText() {
            return text;
          },
        },
      });
    });
    const second = p.locator("tbody tr").nth(1).locator("td");
    await second.first().click();
    await p.keyboard.type("Second");
    await p.keyboard.press("Enter");
    await cell.click();
    await p.keyboard.press("Shift+ArrowDown");
    await cell.click({ button: "right" });
    assert.equal(await p.locator('td[aria-selected="true"]').count(), 2);
    await item("Copy").click();
    const b1 = p.locator("tbody td").nth(1);
    await b1.click({ button: "right" });
    await item("Paste").click();
    await p.getByRole("button", { name: "Confirm paste" }).click();
    assert.equal(await b1.innerText(), "My sheet");
    assert.equal(await second.nth(1).innerText(), "Second");
    await item("Edit").click();
    await item("Undo").click();
    assert.equal(await b1.innerText(), "");
    assert.equal(await second.nth(1).innerText(), "");
    await p.keyboard.press("Shift+F10");
    await item("Redo").click();
    assert.equal(await b1.innerText(), "My sheet");
    assert.equal(await second.nth(1).innerText(), "Second");
    const toolbar = p.getByRole("toolbar", { name: "Home" });
    const bold = toolbar.getByRole("button", { name: "Bold", exact: true });
    await b1.click({ button: "right" });
    assert.equal(await item("Bold").count(), 0);
    await p.keyboard.press("Escape");
    await bold.click();
    assert.equal(await bold.getAttribute("aria-pressed"), "true");
    await p.keyboard.press("Control+b");
    assert.equal(await bold.getAttribute("aria-pressed"), "false");

    await p.keyboard.press("Control+z");
    await p.keyboard.press("Control+z");
    await bold.click();
    assert.equal(
      await b1.evaluate((el) => getComputedStyle(el).fontWeight),
      "700",
    );
    await item("Edit").click();
    await item("Undo").click();
    await item("Edit").click();
    await item("Undo").click();
    await item("Edit").click();
    await item("Undo").click();
    await item("File").click();
    await Promise.all([
      p.waitForEvent("download"),
      item("Download XLSX").click(),
    ]);
    const contents = () =>
      new URL(p.url()).pathname === "/spreadsheet/"
        ? fileAction(p, "All playgrounds")
        : p.getByRole("link", { name: "All playgrounds" }).click();
    await p.context().setOffline(true);
    for (const name of [
      "Data grid",
      "Paste a range",
      "Benchmarks",
      "Spreadsheet",
    ]) {
      await contents();
      await p.getByRole("link", { name, exact: true }).click();
      if (name === "Benchmarks")
        await p
          .getByRole("button", { name: "Run benchmark", exact: true })
          .waitFor();
    }
    await p.getByText("My sheet", { exact: true }).first().waitFor();
    await toolbar.getByRole("button", { name: "Undo", exact: true }).click();
    assert.equal(await cell.innerText(), "");
    await p.goBack();
    await links.first().waitFor();
    await p.goForward();
    await cell.waitFor();
    await p.context().setOffline(false);
    await exerciseTasks(p, base);
    await p.setViewportSize({ width: 375, height: 800 });
    for (const path of ["/", ...paths]) {
      await p.goto(new URL(path!, base).href);
      await p.locator("main").waitFor();
      if (
        path === "/spreadsheet/" ||
        path?.match(
          /^\/demos\/(workbooks|ranges|formulas|formatting|pivots|filters)\/$/,
        )
      ) {
        if (path !== "/spreadsheet/")
          assert.equal(await steps.getAttribute("aria-expanded"), "false");
        if (path === "/spreadsheet/") {
          await noHeader();
          const selected = p.locator('td[tabindex="0"]');
          assert(
            await selected.evaluate(
              (e) => e.getBoundingClientRect().right <= innerWidth,
            ),
            "Initial quantity must be visible on a phone",
          );
          await phoneFonts(p);
          await phoneNumbers(p);
        }
        const editableRow = p.locator("tbody tr:visible").nth(1);
        await editableRow.waitFor();
        assert(
          await editableRow.evaluate(
            (r) => r.getBoundingClientRect().bottom <= innerHeight,
          ),
          path,
        );
        if (path === "/demos/formatting/") {
          assert(
            await editableRow.evaluate(
              (r) => r.getBoundingClientRect().bottom < innerHeight * 0.75,
            ),
            "Make room for multiple data rows",
          );
        }
        if (path === "/spreadsheet/") await showGuide();
        else await steps.click();
        assert((await p.locator("#task-steps li").count()) >= 2);
        assert(
          await p.evaluate(
            () => document.documentElement.scrollWidth <= innerWidth,
          ),
          path,
        );
        await p.getByRole("button", { name: "Hide steps" }).click();
      }
      if (path === "/" || path === "/spreadsheet/")
        assert(
          await p.evaluate(
            () => document.documentElement.scrollWidth <= innerWidth,
          ),
          path,
        );
      if (path !== "/" && path !== "/spreadsheet/")
        await p.getByRole("link", { name: "All playgrounds" }).waitFor();
      assert.match(await p.title(), /Dattum/);
    }
    assert.deepEqual(errors, []);
    console.log(
      "Index, blank sheet, undo, offline navigation and 15 direct routes passed",
    );
  } finally {
    await browser.close();
  }
} finally {
  await server.close();
}

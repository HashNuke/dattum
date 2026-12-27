import { unzipSync, strFromU8 } from "fflate";
import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import type { Browser, Locator, Page } from "playwright";
import { createWorkbook, readStoredCell } from "@dattum/core";
import { deferFileRead } from "./local-file-scenario.js";
import { encodeXlsx } from "../../packages/xlsx/src/export.js";
import { decodeXlsx } from "../../packages/xlsx/src/import.js";
import { checkWriterDialect } from "../../packages/xlsx/writer-contract.js";
import { controls } from "./line-controls.js";
import { fileAction } from "./starter-scenario.js";

const focused = (item: Locator) =>
  item.evaluate((el) => el === document.activeElement);

function stripControls(p: Page) {
  const strip = p.getByRole("navigation", { name: "Worksheets" });
  const tab = (name: string) =>
    strip.getByRole("button", { name, exact: true });
  const plus = tab("Add sheet"),
    list = tab("All sheets");
  const picker = p.getByRole("dialog", { name: "All sheets" });
  const search = picker.getByRole("combobox", { name: "Search sheets" });
  async function active(name: string) {
    await strip
      .getByRole("button", { pressed: true, name, exact: true })
      .waitFor();
    assert(
      await tab(name).evaluate((e) => {
        const r = e.getBoundingClientRect(),
          region = e.parentElement!.getBoundingClientRect();
        return (
          r.left >= region.left - 1 &&
          r.right <= Math.min(region.right, window.innerWidth) + 1
        );
      }),
      name + " is horizontally visible",
    );
  }
  return { strip, tab, plus, list, picker, search, active };
}

/** Edit and navigate on both surfaces. A new sheet has one independent history step. */
export async function exerciseSheets(browser: Browser, base: string) {
  for (const width of [320, 1240]) {
    const touch = width < 500;
    const p = await browser.newPage({
      viewport: { width, height: 720 },
      hasTouch: touch,
    });
    const errors: Error[] = [];
    p.on("pageerror", (e) => errors.push(e));
    p.setDefaultTimeout(5000);
    try {
      await p.goto(new URL("spreadsheet/", base).href);
      const { menu, cell, action, enter } = controls(p);
      const { strip, tab, plus, list, picker, search, active } =
        stripControls(p);
      await active("Sales");
      await plus.waitFor();
      const anchors = async () =>
        Promise.all(
          [plus, list, strip.getByRole("button").nth(2)].map(
            async (el) => (await el.boundingBox())!.x,
          ),
        );
      const [x, y, z] = await anchors();
      assert(x >= 0 && x < y && y < z);
      assert(
        (await strip.boundingBox())!.y > (await cell("A1").boundingBox())!.y,
      );
      await cell("C3").dblclick();
      assert(await plus.isDisabled());
      assert(await list.isDisabled());
      await p.keyboard.press("Escape");
      if (touch) await plus.tap();
      else await plus.click();
      await active("Sheet 1");
      assert(await focused(cell("A1")));
      assert.equal(await cell("A1").innerText(), "");
      await enter("A1", "17");
      await tab("Sales").click();
      assert(await focused(cell("C3")));
      await enter("J2", "='Sheet 1'!A1+1");
      assert.equal(await cell("J2").innerText(), "18");
      await action("Undo").click();
      await action("Undo").click();
      await action("Undo").click();
      await active("Sales");
      assert.equal(await tab("Sheet 1").count(), 0);
      await action("Redo").click();
      await active("Sheet 1");
      await action("Redo").click();
      assert.equal(await cell("A1").innerText(), "17");
      await list.click();
      await picker.waitFor();
      assert(await focused(search));
      assert.equal(
        await picker.getByRole("option", { selected: true }).innerText(),
        "Sheet 1",
      );
      await search.fill("missing");
      await picker.getByText("No matching sheets").waitFor();
      await p.keyboard.press("Enter");
      assert(await picker.isVisible());
      await p.keyboard.press("Escape");
      await picker.waitFor({ state: "hidden" });
      assert(await focused(list));
      await list.click();
      await search.fill("VeN");
      await p.keyboard.press("Enter");
      await active("Inventory");
      await list.click();
      await search.press("Home");
      await search.press("ArrowDown");
      await search.press("ArrowDown");
      await search.press("Enter");
      await active("Sheet 1");
      await list.click();
      await picker.getByRole("option", { selected: true }).click();
      assert(await focused(list));
      await fileAction(p, "New blank workbook");
      const blank = await p.getByRole("main").getAttribute("aria-label");
      assert(blank);
      await menu("Insert").click();
      await menu("Sheet").press("Enter");
      await active("Sheet 2");
      await menu("Edit").click();
      await menu("Review changes").click();
      const pane = p.getByRole("complementary", { name: "Review changes" });
      await pane.getByText("Sheet added or removed").waitFor();
      assert(await plus.isDisabled());
      if (!touch) {
        await menu("Insert").click();
        assert(await menu("Sheet").isDisabled());
        await p.keyboard.press("Escape");
      }
      await pane.getByRole("button", { name: /Close/ }).click();
      assert(await plus.isEnabled(), "Closing tools immediately restores Add");
      await enter("A1", "42");
      await enter("B1", "=A1*2");
      await plus.click();
      await active("Sheet 3");
      await fileAction(p, "Switch to Sales workbook");
      await active("Sheet 1");
      assert.equal(await cell("A1").innerText(), "17");
      await fileAction(p, "Switch to " + blank);
      await active("Sheet 3");
      if (!touch) await roundTrip(p, blank);
      for (let i = 4; i <= 13; i++) await plus.click();
      await active("Sheet 13");
      assert.deepEqual((await anchors()).slice(0, 2), [x, y]);
      assert(
        await strip.evaluate(
          (el) =>
            document.documentElement.scrollWidth <= window.innerWidth &&
            el.getBoundingClientRect().right <= window.innerWidth,
        ),
      );
      if (touch) await list.tap();
      else await list.click();
      await search.fill("Sheet 1");
      assert.equal(await picker.getByRole("option").count(), 5);
      await picker
        .getByRole("option", { name: "Sheet 1", exact: true })
        .click();
      await active("Sheet 1");
      await list.click();
      await search.press("End");
      await search.press("Enter");
      await active("Sheet 13");
      await verifyPending(p);
      assert.deepEqual(errors, []);
    } finally {
      await p.close();
    }
  }
}

/** Read the downloaded packages and open them again via the real browser picker. */
async function roundTrip(p: Page, blank: string) {
  const { tab, plus, list, active, picker } = stripControls(p);
  for (const profile of ["transitional", "strict"] as const) {
    const [download] = await Promise.all([
      p.waitForEvent("download"),
      fileAction(
        p,
        profile === "strict" ? "Download Strict XLSX" : "Download XLSX",
      ),
    ]);
    const buffer = await readFile(await download.path());
    const name = "added-sheets-" + profile + ".xlsx";
    if (process.env.DATTUM_OUTPUT)
      await download.saveAs(process.env.DATTUM_OUTPUT + "/" + name);
    checkWriterDialect(buffer, profile);
    const files = unzipSync(buffer);
    assert.match(strFromU8(files["xl/workbook.xml"]), /activeTab="2"/);
    for (const i of [1, 2, 3]) {
      const sheet = strFromU8(files["xl/worksheets/sheet" + i + ".xml"]);
      assert.equal(sheet.includes('tabSelected="1"'), i === 3);
    }
    assert.match(strFromU8(files["xl/worksheets/sheet2.xml"]), /<f>A1\*2<\/f>/);
    assert(!strFromU8(files["xl/worksheets/sheet3.xml"]).includes("<c "));
    const { workbook, activeSheetId } = await decodeXlsx(buffer);
    assert.equal(activeSheetId, workbook.sheets[2].id);
    assert.deepEqual(
      workbook.sheets.map((s) => s.name),
      ["Sheet 1", "Sheet 2", "Sheet 3"],
    );
    assert.equal(readStoredCell(workbook.sheets[1], { row: 0, column: 0 }), 42);
    const [chooser] = await Promise.all([
      p.waitForEvent("filechooser"),
      fileAction(p, "Open XLSX"),
    ]);
    await chooser.setFiles({
      name,
      buffer,
      mimeType: "application/octet-stream",
    });
    await p.getByRole("main", { name, exact: true }).waitFor();
    await active("Sheet 3");
    assert(await plus.isDisabled());
    await p.getByText(/Sheet structure is read-only/).waitFor();
    await list.click();
    await picker.getByRole("option", { name: "Sheet 2" }).click();
    await active("Sheet 2");
    assert.equal(await controls(p).cell("A1").innerText(), "42");
    await tab("Sheet 3").click();
    await active("Sheet 3");
    p.once("dialog", (d) => d.accept());
    await fileAction(p, "Close workbook");
    await fileAction(p, "Switch to " + blank);
    await p.getByRole("main", { name: blank, exact: true }).waitFor();
  }
}

/** A worker can finish while the user is choosing a tab. Do not steal focus or lose a view. */
async function verifyPending(p: Page) {
  const { tab, list, active, search, picker } = stripControls(p);
  const buffer = Buffer.from(
    encodeXlsx(
      createWorkbook([
        {
          id: "a",
          name: "Team  Sales",
          cells: [{ row: 999, column: 50, value: 42 }],
        },
        { id: "b", name: "Team Sales" },
        { id: "c", name: "Long worksheet name for testing" },
      ]),
    ),
  );
  await deferFileRead(p);
  const [chooser] = await Promise.all([
    p.waitForEvent("filechooser"),
    fileAction(p, "Open XLSX"),
  ]);
  await chooser.setFiles({
    name: "scroll.xlsx",
    buffer,
    mimeType: "application/octet-stream",
  });
  await p.getByRole("button", { name: "Cancel import" }).waitFor();
  await list.click();
  await search.fill("Sheet 1");
  await p.evaluate(() => document.dispatchEvent(new Event("resume-read")));
  await p.getByText("scroll.xlsx is ready.").waitFor();
  assert(await focused(search));
  assert.equal(await search.inputValue(), "Sheet 1");
  await picker.getByRole("option", { name: "Sheet 1", exact: true }).click();
  await active("Sheet 1");
  await p.getByRole("button", { name: "Switch workbook" }).click();
  await active("1 · Team Sales");
  await p.getByRole("button", { name: /Review import/ }).click();
  const details = p.getByRole("dialog", { name: "Import details" });
  await details.getByText(/Sheet structure is read-only/).waitFor();
  await details.getByRole("button", { name: "Close" }).click();
  const viewport = p.locator(".sheet-window");
  const before = await viewport.evaluate((el) => {
    el.scrollTop = 500;
    el.scrollLeft = 400;
    return [el.scrollTop, el.scrollLeft];
  });
  assert.deepEqual(before, [500, 400]);
  await list.click();
  await search.fill("team sales");
  assert.deepEqual(await picker.getByRole("option").allTextContents(), [
    "1 · Team  Sales",
    "2 · Team Sales",
  ]);
  await picker.getByRole("option", { name: "2 · Team Sales" }).click();
  await active("2 · Team Sales");
  await tab("1 · Team Sales").click();
  await active("1 · Team Sales");
  await p.evaluate(
    () =>
      new Promise<void>((r) =>
        requestAnimationFrame(() => requestAnimationFrame(() => r())),
      ),
  );
  assert.deepEqual(
    await viewport.evaluate((el) => [el.scrollTop, el.scrollLeft]),
    before,
  );
  await list.click();
  await search.fill("worksheet");
  await search.press("Enter");
  await active("3 · Long worksheet name for testing");
}

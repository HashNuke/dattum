import assert from "node:assert/strict";
import { build } from "esbuild";
import type { Browser } from "playwright";

/** Exercise the opt-in display binding against a local installation. */
export async function checkView(browser: Browser, dir: string) {
  const result = await build({
    stdin: {
      resolveDir: dir,
      contents: `
    import {createAuthoredWorkbook,createWorkbook,createWorkbookPresenter,viewTools} from "@dattum/core";
    import {bindWorksheetView,bindFormulaHighlights,mountWorksheet} from "@dattum/dom";
    import "@dattum/dom/style.css";
    import "@dattum/dom/compact.css";
    import "@dattum/dom/view.css";
    import "@dattum/dom/formula.css";
    const workbook=createWorkbook([{id:"s",name:"Sales",cells:[
    {row:0,column:0,value:1},{row:0,column:1,value:{formula:"A1+1"}}
    ]},{id:"n",name:"Notes"}],1900,[{sheetId:"s",row:0,column:0,rows:1,columns:1,appearance:{border:"#112233"}}]);
    const {editor,entry}=createAuthoredWorkbook({source:"new",workbook,formulas:true});
    const p=createWorkbookPresenter(editor,{entry});
    const view=viewTools(p);
    const host=document.querySelector("main");
    const mount=()=>mountWorksheet(host,{presenter:p,rows:60,columns:24,highlight:bindFormulaHighlights,
    view:bindWorksheetView,menus:{bar:[view.group],commands:view.commands}});
    let release=mount();
    Object.assign(window,{p,view,remount(){release();release=mount()},stopView(){release();p.dispose()}});
   `,
    },
    bundle: true,
    format: "iife",
    write: false,
    outfile: "worksheet.js",
  });
  const page = await browser.newPage({ viewport: { width: 580, height: 580 } });
  page.setDefaultTimeout(5000);
  const errors: Error[] = [];
  page.on("pageerror", (e) => errors.push(e));
  try {
    await page.setContent(
      '<style>body{margin:0}.dattum-viewport{height:310px}</style><main class="dattum-compact"></main>',
    );
    for (const file of result.outputFiles.filter((f) =>
      f.path.endsWith(".css"),
    ))
      await page.addStyleTag({ content: file.text });
    await page.addScriptTag({
      content: result.outputFiles.find((f) => f.path.endsWith(".js"))!.text,
    });
    const zoom = (level: number) =>
      page.evaluate("window.view.setZoom(" + level + ")");
    const field = page.getByRole("textbox", { name: "Cell value" }),
      inline = page.getByRole("textbox", { name: "Edit cell" });
    const cell = (row: number, col: number) =>
      page.locator('td[data-row="' + row + '"][data-column="' + col + '"]');
    const viewport = page.locator(".dattum-viewport");
    const shadow = () =>
      cell(0, 0).evaluate((e) => getComputedStyle(e).boxShadow);
    const border = await shadow();
    assert.match(border, /17, 34, 51/);
    await page.evaluate(
      "window.view.setGridlines(false);window.view.setFormulaBar(false)",
    );
    assert.equal(await shadow(), border);
    assert.equal(
      await cell(1, 1).evaluate((e) =>
        getComputedStyle(e).getPropertyValue("--line").trim(),
      ),
      "transparent",
    );
    assert.equal(
      await page
        .locator("thead th")
        .first()
        .evaluate((e) => getComputedStyle(e).borderRightColor),
      "rgb(226, 230, 235)",
    );
    assert(!(await field.isVisible()));
    await page.evaluate('window.p.previewPaste("4")');
    assert(!(await field.isVisible()));
    assert(
      await page.getByRole("button", { name: "Confirm paste" }).isVisible(),
    );
    await page.getByRole("button", { name: "Cancel" }).click();
    assert(!(await field.isVisible()));
    await cell(0, 1).dblclick();
    assert(await inline.isVisible());
    assert(!(await field.isVisible()));
    await inline.evaluate((el: HTMLTextAreaElement) =>
      el.setSelectionRange(1, 3),
    );
    await zoom(150);
    assert.deepEqual(
      await inline.evaluate((el: HTMLTextAreaElement) => [
        el === document.activeElement,
        el.selectionStart,
        el.selectionEnd,
      ]),
      [true, 1, 3],
    );
    const ink = page.locator("td .dattum-syntax");
    assert.deepEqual(await ink.boundingBox(), await inline.boundingBox());
    await page.evaluate("window.remount()");
    assert.equal(await field.inputValue(), "=A1+1");
    await field.press("Escape");
    assert(!(await field.isVisible()));

    const offset = () =>
      page.locator('td[tabindex="0"]').evaluate((el) => {
        const rect = el.getBoundingClientRect(),
          corner = document.querySelector("th")!.getBoundingClientRect();
        return [rect.left - corner.right, rect.top - corner.bottom];
      });
    await zoom(100);
    await page.evaluate("window.p.select({row:18,column:9})");
    await viewport.evaluate((el) => {
      el.scrollLeft = 601;
      el.scrollTop = 224;
    });
    const original = await offset();
    for (let i = 0; i < 4; i++)
      for (const level of [50, 75, 125, 200, 100]) {
        await zoom(level);
        const current = await offset();
        if (level === 100)
          assert.deepEqual(current, original, "zoom should not drift");
        assert(
          current[0] >= -1 && current[1] >= -1,
          "active cell under headings",
        );
      }
    await viewport.evaluate((el) => {
      el.scrollLeft = 1531;
      el.scrollTop = 911;
    });
    const before = await offset();
    const menuAction = async (name: string) => {
      await page.getByRole("menuitem", { name: "View", exact: true }).click();
      await page.getByRole("menuitemcheckbox", { name, exact: true }).click();
    };
    await menuAction("Gridlines");
    assert.deepEqual(
      await offset(),
      before,
      "View menu must not focus-scroll to the offscreen selection",
    );
    await menuAction("Zoom 200%");
    assert((await offset())[0] < 0, "keep manual scroll");
    await menuAction("Zoom 100%");
    assert.deepEqual(await offset(), before);

    await viewport.evaluate((el) => {
      el.scrollLeft = 1168;
      el.scrollTop = 640;
    });
    const leading = () =>
      page.evaluate(() => {
        const corner = document.querySelector("th")!.getBoundingClientRect();
        const cell = document
          .elementFromPoint(corner.right + 1, corner.bottom + 1)
          ?.closest("td");
        return cell && [cell.dataset.row, cell.dataset.column];
      });
    const first = await leading();
    assert.deepEqual(first, ["26", "10"]);
    await zoom(50);
    assert.deepEqual(
      await leading(),
      first,
      "keep the first partially visible cell",
    );
    await page.evaluate('window.p.activate("n")');
    await zoom(200);
    await cell(0, 0).click();
    await zoom(100);
    await viewport.evaluate((el) => {
      el.scrollLeft = 120;
      el.scrollTop = 30;
    });
    await menuAction("Zoom 200%");
    await page.keyboard.press("F2");
    const editorOffset = await offset();
    assert(
      editorOffset.every((value) => value >= -1),
      "edit must reveal a scrolled-out A1, even after zoom",
    );
    await inline.press("Escape");
    for (const direction of ["Right", "Right", "Right", "Left", "Left"])
      await page.keyboard.press("Arrow" + direction);
    assert(
      (await offset())[0] >= -1,
      "left arrow must clear the sticky row numbers",
    );
    await page.keyboard.press("F2");
    assert((await offset())[0] >= -1, "inline editor under sticky row numbers");
    await inline.press("Escape");
    for (let i = 0; i < 10; i++) await page.keyboard.press("ArrowDown");
    for (let i = 0; i < 9; i++) await page.keyboard.press("ArrowUp");
    assert(
      (await offset())[1] >= -1,
      "up arrow must clear sticky column titles",
    );
    await viewport.evaluate((el) => {
      el.scrollLeft = el.scrollTop = 0;
    });
    const handle = page.getByRole("separator", {
      name: "Resize column B",
      exact: true,
    });
    await handle.waitFor();
    const width = async () =>
      Number(await handle.getAttribute("aria-valuenow"));
    for (const delta of [1, -1, 3, -3]) {
      const rect = (await handle.boundingBox())!;
      const start = await width(),
        x = rect.x + rect.width / 2,
        y = rect.y + rect.height / 2;
      await page.mouse.move(x, y);
      await page.mouse.down();
      await page.mouse.move(x + delta, y);
      await page.mouse.up();
      assert.equal(
        await width(),
        start + Math.sign(delta) * Math.round(Math.abs(delta) / 2),
      );
    }
    const rect = (await handle.boundingBox())!;
    const start = await width(),
      x = rect.x + rect.width / 2,
      y = rect.y + rect.height / 2;
    await page.mouse.move(x, y);
    await page.mouse.down();
    await page.mouse.move(x + 48, y);
    await page.locator(".dattum-size-preview").waitFor();
    await zoom(75);
    await page.mouse.up();
    assert(!(await page.locator(".dattum-size-preview").count()));
    assert.equal(await width(), start);
    await page.evaluate("window.stopView()");
    assert.equal(await page.locator("main > *").count(), 0);
    assert.deepEqual(errors, []);
  } finally {
    await page.close();
  }
}

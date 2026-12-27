import assert from "node:assert/strict";
import { build } from "esbuild";
import type { Browser } from "playwright";

/** Project distant addresses into the same sized table, including after a column resize. */
export async function checkDensity(browser: Browser, dir: string) {
  const result = await build({
    stdin: {
      resolveDir: dir,
      contents: `
 import {createWorkbookEditor,createWorkbook,createWorkbookPresenter} from "@dattum/core";
 import {mountWorksheet,bindNameBox} from "@dattum/dom";
 import "@dattum/dom/name-box.css";
 import "@dattum/dom/style.css";
 import "@dattum/dom/compact.css";
 const editor=createWorkbookEditor(createWorkbook([{name:"Data",id:"s"},{name:"Notes",id:"n"}]));
 const p=createWorkbookPresenter(editor);
 const host=document.querySelector("main");
 const stop=mountWorksheet(host,{presenter:p,rows:10,columns:18});
 window.jump=(n,column=1)=>p.select({row:n-1,column});
 window.sheet=id=>p.activate(id);
 window.saveWidth=()=>editor.applyLayout(0,[{sheetId:"s",kind:"width",column:2,pixels:197}]);
 let box;
 window.showBox=()=>{box=bindNameBox(host.querySelector(".dattum-value-bar strong"),p)};
 window.hideBox=()=>box.dispose();
 window.release=()=>{box?.dispose();stop();p.dispose()};
 `,
    },
    bundle: true,
    format: "iife",
    write: false,
    outfile: "worksheet.js",
  });
  const page = await browser.newPage({
    viewport: { width: 1240, height: 800 },
  });
  const errors: Error[] = [];
  page.on("pageerror", (e) => errors.push(e));
  try {
    await page.setContent(
      "<style>body{margin:0}.dattum-viewport{height:184px}</style><main></main>",
    );
    for (const out of result.outputFiles) {
      if (out.path.endsWith(".css"))
        await page.addStyleTag({ content: out.text });
      else await page.addScriptTag({ content: out.text });
    }
    const grid = page.getByRole("grid");
    const viewport = page.locator(".dattum-viewport");
    const size = async () =>
      grid.evaluate((t) => {
        const grid = t as HTMLTableElement;
        const head = grid.tHead!.rows[0].cells,
          rows = grid.tBodies[0].rows;
        const last = rows[rows.length - 1].cells[0],
          td = rows[1].cells[1],
          rect = last.getBoundingClientRect();
        const corner = head[0].getBoundingClientRect();
        return {
          gutter: corner.width,
          row: rect.height,
          label: last.innerText,
          title: corner.height,
          aligned:
            rect.left === corner.left &&
            rect.width === corner.width &&
            head[2].getBoundingClientRect().left ===
              rows[2].cells[2].getBoundingClientRect().left,
          fits: last.scrollWidth <= last.clientWidth,
          col: head[2].getBoundingClientRect().width,
          stored: head[3].getBoundingClientRect().width,
          margin: parseFloat(getComputedStyle(td).scrollMarginLeft),
          total: grid.getBoundingClientRect().width,
          rows: rows.length,
        };
      });
    const old = await size();
    assert.deepEqual(
      [old.gutter, old.title, old.row, old.col],
      [84, 36, 36, 150],
    );
    const handle = (name: string) =>
      page.getByRole("separator", { name: "Resize " + name, exact: true });
    await page.setViewportSize({ width: 3200, height: 800 });
    await page.evaluate("window.jump(2,0)");
    const wide = await size();
    await handle("column B").press("ArrowRight");
    const wider = await size();
    assert(
      Math.abs(wide.gutter - wider.gutter) <= 1,
      JSON.stringify({ wide, wider }),
    );
    assert(Math.abs(wider.col - wide.col - 8) <= 1);
    assert(Math.abs(wide.stored - wider.stored) <= 1);
    await handle("column B").press("Home");
    await page
      .locator("main")
      .evaluate((m) => m.classList.add("dattum-compact"));
    // A wide host cannot distribute its spare space into the sticky
    // corner. Otherwise the first resize actually shrinks the data column.
    await page.setViewportSize({ width: 2400, height: 800 });
    await page.waitForFunction(
      () =>
        document
          .querySelector('[aria-label="Resize column B"]')
          ?.getAttribute("aria-valuenow") === "108",
      null,
      { timeout: 2000 },
    );
    const start = await size();
    assert.deepEqual(
      [start.gutter, start.title, start.row, start.col],
      [36, 24, 24, 108],
    );
    await handle("column B").press("ArrowRight");
    assert.equal((await size()).col, 116);
    assert.equal((await size()).gutter, 36);
    await page.setViewportSize({ width: 1240, height: 800 });
    await page.evaluate("window.saveWidth()");
    const resized = await size();
    assert.equal(resized.col, 116);
    assert.equal(resized.stored, 197);
    await viewport.evaluate((e) => {
      e.scrollTop = 82;
      e.scrollLeft = 324;
    });
    const offset = await viewport.evaluate((e) => e.scrollLeft);
    for (const [row, gutter] of [
      [99, 36],
      [100, 44],
      [101, 44],
      [999, 44],
      [1000, 52],
      [50000, 60],
      [100000, 68],
      [1048576, 76],
    ]) {
      await page.evaluate("window.jump(" + row + ")");
      const current = await size();
      assert.equal(current.label, String(row));
      assert.equal(current.rows, 10);
      assert(current.fits && current.aligned, JSON.stringify(current));
      assert.equal(current.gutter, gutter);
      assert.equal(current.margin, gutter);
      assert.equal(current.col, 116);
      assert.equal(current.stored, 197);
      assert.equal(current.total - resized.total, gutter - 36);
      assert.equal(await viewport.evaluate((e) => e.scrollLeft), offset);
    }
    await page.evaluate("window.jump(1048576,16383)");
    const end = await size();
    assert(end.fits && end.aligned);
    assert.equal(end.gutter, 76);
    assert.equal(
      await page.locator(".dattum-value-bar strong").innerText(),
      "XFD1048576",
    );
    await page.evaluate('window.sheet("n")');
    const fresh = await size();
    assert.equal(fresh.gutter, 36);
    assert.equal(fresh.col, 108);
    await page.evaluate('window.sheet("s")');
    assert.equal((await size()).gutter, 76);
    await page.evaluate("window.jump(1,0)");
    assert.equal((await size()).col, 116);
    for (const zoom of [0.5, 2, 1]) {
      await grid.evaluate(
        (g, scale) => ((g as HTMLElement).style.zoom = String(scale)),
        zoom,
      );
      await page.evaluate("window.jump(2,0)");
      assert.equal((await size()).gutter, 36 * zoom);
      assert.equal((await size()).col, 116 * zoom);
      assert.equal((await size()).stored, 197 * zoom);
      assert.equal(
        await handle("column B").getAttribute("aria-valuenow"),
        "116",
      );
      await handle("column B").press("ArrowRight");
      assert.equal((await size()).col, 124 * zoom);
      await handle("column B").press("ArrowLeft");
      await viewport.evaluate((el) => {
        el.scrollTop = 0;
        el.scrollLeft = 0;
      });
      for (const axis of ["column B", "row 1"]) {
        const col = axis === "column B";
        const box = (await handle(axis).boundingBox())!;
        const x = box.x + box.width / 2,
          y = box.y + box.height / 2;
        await page.mouse.move(x, y);
        await page.mouse.down();
        const delta = 16 * zoom;
        await page.mouse.move(col ? x + delta : x, col ? y : y + delta, {
          steps: 4,
        });
        await page.mouse.up();
        const after = (await handle(axis).boundingBox())!;
        assert.equal(
          col ? after.x - box.x : after.y - box.y,
          delta,
          axis + " drag at " + zoom,
        );
        if (col) {
          await handle(axis).press("ArrowLeft");
          await handle(axis).press("ArrowLeft");
        } else await handle(axis).press("Home");
      }
    }
    await handle("column B").press("Home");
    assert.equal((await size()).col, 108);
    assert.equal(await handle("row 1").getAttribute("aria-valuenow"), "24");
    await handle("row 1").press("ArrowDown");
    const first = page.locator("tbody th").first();
    assert.equal((await first.boundingBox())!.height, 32);
    await page.setViewportSize({ width: 375, height: 800 });
    assert.equal((await size()).gutter, 44);
    assert.equal((await size()).col, 97.5);
    assert.equal((await size()).stored, 197);
    assert.equal((await first.boundingBox())!.height, 32);
    await handle("row 1").press("Home");
    assert.equal((await first.boundingBox())!.height, 28);
    await page.emulateMedia({ forcedColors: "active" });
    await page.evaluate("window.jump(100000)");
    assert((await size()).fits);
    await page.evaluate("window.showBox()");
    const box = page.getByRole("textbox", { name: "Name box", exact: true });
    assert.equal(await box.inputValue(), "B100000");
    assert.equal(await box.evaluate((e) => getComputedStyle(e).height), "30px");
    await box.fill("Notes!B2:D4");
    await box.press("Enter");
    assert.equal(await box.inputValue(), "B2:D4");
    assert.equal(await page.locator("td[aria-selected=true]").count(), 9);
    assert(
      await page.locator('td[data-row="3"][data-column="3"]:focus').count(),
    );
    await box.fill("Data!$XFD$1048576");
    await box.press("Enter");
    assert.equal(await box.inputValue(), "XFD1048576");
    await page.evaluate("window.hideBox()");
    assert.equal(await box.count(), 0);
    const original = page.locator(".dattum-value-bar strong");
    assert(await original.isVisible());
    assert.equal(await original.innerText(), "XFD1048576");
    await page.evaluate("window.release()");
    assert.deepEqual(errors, []);
  } finally {
    await page.close();
  }
}

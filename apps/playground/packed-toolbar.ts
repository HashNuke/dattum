import { checkFormulaIcons } from "./packed-icons.js";
import assert from "node:assert/strict";
import { build } from "esbuild";
import type { Browser } from "playwright";

/** A custom palette group must fit its labels and keep each split action adjacent. */
export async function checkToolbar(browser: Browser, dir: string) {
  const result = await build({
    stdin: {
      resolveDir: dir,
      contents: `
 import {createWorkbookEditor,createWorkbook,createWorkbookPresenter,fontTools,formulaTools} from "@dattam/core";
 import {mountWorksheet,createWorksheetToolbar} from "@dattam/dom";
 import "@dattam/dom/style.css";
 import "@dattam/dom/toolbar.css";
 const presenter=createWorkbookPresenter(createWorkbookEditor(createWorkbook([{name:"Sheet",id:"s"}])));
 const toolbar=createWorksheetToolbar({layout:"ribbon"});
 const fonts=fontTools({repeatColors:true});
 const stop=mountWorksheet(document.querySelector("main"),{presenter,rows:4,columns:3,menus:{
 toolbar,bar:[toolbar.group],commands:[...fonts.commands,...toolbar.commands,{
 id:"app:paper",label:"Preferred page dimensions",choices:[{key:"a4",label:"A4"}],current:()=>undefined,choose:()=>{}
 }],ribbon:[{label:"Design",items:["applyFill","fillColor","app:paper","applyTextColor","textColor"]}]
 }});
 window.relayout=()=>toolbar.setLayout("compact");
 window.release=()=>{stop();presenter.dispose()};
 window.bare=()=>{
 const view=createWorkbookPresenter(createWorkbookEditor(createWorkbook([{name:"Sheet",id:"s"}])));
 const {group,commands}=formulaTools();
 const remove=mountWorksheet(document.querySelector("main"),{presenter:view,rows:4,columns:3,menus:{ribbon:[group],commands}});
 window.release=()=>{remove();view.dispose()};
 };
 `,
    },
    bundle: true,
    format: "iife",
    write: false,
    outfile: "worksheet.js",
  });
  const page = await browser.newPage();
  try {
    await page.setContent("<main></main>");
    for (const out of result.outputFiles) {
      if (out.path.endsWith(".css"))
        await page.addStyleTag({ content: out.text });
      else await page.addScriptTag({ content: out.text });
    }
    const toolbar = page.getByRole("toolbar");
    const check = async () => {
      const rectangles = await toolbar.locator("button").evaluateAll((nodes) =>
        nodes.map((b) => {
          const r = b.getBoundingClientRect();
          return {
            top: r.top,
            r: r.right,
            l: r.left,
            width: b.clientWidth,
            needed: b.scrollWidth,
          };
        }),
      );
      assert.equal(rectangles.length, 5);
      for (const [i, button] of rectangles.entries()) {
        assert(button.width >= button.needed, JSON.stringify(rectangles));
        if (i % 3 === 0) {
          assert.equal(button.top, rectangles[i + 1].top);
          assert.equal(button.r, rectangles[i + 1].l);
        }
      }
    };
    for (const width of [1240, 375]) {
      await page.setViewportSize({ width, height: 800 });
      await check();
    }
    await page.getByRole("menuitem", { name: "View" }).click();
    const popup = page.getByRole("menu");
    assert(await popup.isVisible());
    await page.evaluate("window.relayout()");
    assert(
      !(await popup.isVisible()),
      "Close an obsolete View menu on external layout change",
    );
    await check();
    await page.locator('[data-command="fillColor"]').click();
    await page
      .getByRole("menuitemradio", { name: "Mint", exact: true })
      .click();
    assert.equal(
      await page
        .locator("td")
        .first()
        .evaluate((e) => (e as HTMLElement).style.backgroundColor),
      "rgb(216, 243, 222)",
    );
    await page.evaluate("window.release()");
    assert.equal(await toolbar.count(), 0);
    await page.evaluate("window.bare()");
    await checkFormulaIcons(page);
    await page.evaluate("window.release()");
  } finally {
    await page.close();
  }
}

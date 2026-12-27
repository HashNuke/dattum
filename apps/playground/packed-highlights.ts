import assert from "node:assert/strict";
import { build } from "esbuild";
import type { Browser } from "playwright";

/** Load the optional stylesheet from the tarball and exercise the plain JS mount. */
export async function checkHighlights(browser: Browser, dir: string) {
  const source = `
 import {createAuthoredWorkbook,createWorkbook,createWorkbookPresenter} from "@dattum/core";
 import {mountWorksheet,bindFormulaHighlights} from "@dattum/dom";
 import "@dattum/dom/style.css";
 import "@dattum/dom/formula.css";
 const workbook=createWorkbook(["Sales","Stock"].map(name=>({
 id:name,name,cells:[{row:0,column:0,value:{formula:"Sales!B1+B1"}},{row:0,column:1,value:2},{row:1,column:0,value:{formula:"1+\\r\\n2"}}]
 })),1900,[{sheetId:"Sales",row:0,column:0,rows:1,columns:1,
 appearance:{align:"center",fontFamily:"Georgia",fontSize:14,fill:"#25549F",color:"#FFFFFF"}}]);
 const {editor,entry}=createAuthoredWorkbook({source:"new",formulas:true,workbook});
 const presenter=createWorkbookPresenter(editor,{entry});
 const stop=mountWorksheet(document.querySelector("main"),{presenter,rows:3,columns:3,highlight:bindFormulaHighlights});
 document.querySelector("#format").onclick=()=>editor.applyFormats(0,[{
 sheetId:"Sales",row:0,column:0,rows:1,columns:1,appearance:{align:"left",fontFamily:"Arial",fill:"#FFFFFF"}}]);
 document.querySelector("#next").onclick=()=>presenter.activate("Stock");
 document.querySelector("#stop").onclick=()=>{presenter.draft("=1","formula");stop();presenter.dispose()};
 `;
  const result = await build({
    stdin: { contents: source, resolveDir: dir },
    bundle: true,
    format: "iife",
    write: false,
    outfile: "worksheet.js",
  });
  const page = await browser.newPage();
  try {
    const errors: Error[] = [];
    page.on("pageerror", (error) => errors.push(error));
    await page.setContent(
      '<button id="format">Format</button><button id="next">Next</button><button id="stop">Stop</button><main></main>',
    );
    await page.addStyleTag({
      content: result.outputFiles.find((f) => f.path.endsWith(".css"))!.text,
    });
    await page.addScriptTag({
      content: result.outputFiles.find((f) => f.path.endsWith(".js"))!.text,
    });
    const colors = () =>
      page
        .locator('.dattam-value-bar [data-kind="reference"]')
        .evaluateAll((els) => els.map((e) => e.getAttribute("data-color")));
    assert.deepEqual(await colors(), ["0", "0"]);
    await page.locator("td").first().dblclick();
    const inline = page.locator("td .dattam-syntax");
    assert(
      await inline.evaluate((el) => {
        const ink = getComputedStyle(el),
          field = getComputedStyle(el.nextElementSibling!);
        return (
          ink.textAlign === "center" &&
          ink.fontFamily.includes("Georgia") &&
          ink.font === field.font &&
          ink.padding === field.padding &&
          ink.backgroundColor === "rgb(37, 84, 159)" &&
          field.caretColor === "rgb(255, 255, 255)"
        );
      }),
      "keep centered text aligned and the caret visible on dark fills",
    );
    await page.locator("#format").click();
    const restyled = await inline.evaluate((el) => {
      const ink = getComputedStyle(el),
        field = getComputedStyle(el.nextElementSibling!);
      return (
        ink.textAlign === "left" &&
        ink.fontFamily.includes("Arial") &&
        ink.font === field.font &&
        ink.backgroundColor === "rgb(255, 255, 255)"
      );
    });
    await page.addStyleTag({
      content: ".dattam-sheet textarea {white-space:pre;overflow-wrap:normal}",
    });
    const editor = page.locator("td textarea");
    await editor.focus();
    await editor.press("Control+End");
    await page.keyboard.insertText("+B1".repeat(90));
    const metrics = [];
    for (const field of [editor, page.getByLabel("Cell value")]) {
      await field.press("Control+End");
      await field.evaluate(
        () =>
          new Promise<void>((resolve) =>
            requestAnimationFrame(() => requestAnimationFrame(() => resolve())),
          ),
      );
      metrics.push(
        await field.evaluate((e) => [
          e.scrollLeft,
          e.previousElementSibling!.scrollLeft,
        ]),
      );
    }
    assert(
      restyled,
      "realign after host formatting even when text is unchanged",
    );
    for (const [scroll, mirror] of metrics) {
      assert(scroll > 0, "scroll native text horizontally");
      assert.equal(mirror, scroll, "follow native horizontal scrolling");
    }
    await page.keyboard.press("Escape");
    await page.locator("#next").click();
    assert.deepEqual(
      await colors(),
      ["0", "1"],
      "local references follow the active sheet even for identical formula text",
    );
    await page.locator('td[data-row="1"][data-column="0"]').dblclick();
    assert.deepEqual(await page.locator(".dattam-syntax").allTextContents(), [
      "=1+\n2",
      "=1+\n2",
    ]);
    await page.keyboard.press("Escape");
    await page.locator("#stop").click();
    assert.equal(await page.locator("main > *").count(), 0);
    assert.deepEqual(errors, []);
  } finally {
    await page.close();
  }
}

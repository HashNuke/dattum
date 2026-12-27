import assert from "node:assert/strict";
import { gzipSync } from "node:zlib";
import { build } from "esbuild";
import type { Browser, Page } from "playwright";
import { controls } from "./line-controls.js";

/** Mount each real host from the embedding demo. Keep this opt-in bundle
 * separate from the minimal host budgets and use the installed tarballs. */
export async function checkWorkbookHosts(
  browser: Browser,
  dir: string,
  major: number,
) {
  for (const kind of ["plain", "composed", "prebuilt"] as const) {
    const fixture = await build({
      stdin: {
        resolveDir: dir,
        contents: `
        import {mount} from "./hosts/${kind}.js";
        import {createWorkbook,createWorkbookEditor,createCalculation,homeRibbon,numberTools} from "@dattum/core";
        import "@dattum/dom/style.css";
        import "@dattum/dom/compact.css";
        const editor=createWorkbookEditor(createWorkbook([{name:"Orders",id:"s",cells:[
          {row:0,column:0,value:"Product"},{row:0,column:1,value:"Amount"},
          {row:1,column:0,value:"Tea"},{row:1,column:1,value:6},
          {row:2,column:0,value:"Coffee"},{row:2,column:1,value:20},
          {row:3,column:0,value:"Cocoa"},{row:3,column:1,value:12},
          {row:4,column:1,value:{formula:"SUM(B2:B4)"}}
        ]}]));
        const host=document.querySelector("main");
        const calc=createCalculation(editor);
        const numbers=numberTools();
        let checks=0,commands=0,skipped=0,owner,release,settle;
        const menus={
          ribbon:[...homeRibbon,numbers.group,{label:"Orders",items:["orders:total"]}],
          commands:[...numbers.commands,{id:"orders:total",label:"Check total",
            enabled(){checks++;return true},
            async run({presenter,closed}){
              owner=presenter;
              if(window.defer)await new Promise(r=>settle=r);
              if(closed())skipped++;
              else {
                commands++;
                document.querySelector("output").textContent=String(calc.read({sheetId:"s",row:4,column:1}));
              }
            }
          }]
        };
        function start(){release=mount(host,editor,menus)}
        start();
        Object.assign(window,{start,stopHost(){release()},
          async finish(){
            if(!owner.isDisposed()||!settle)throw Error("Pending command or presenter lifetime");
            const before=checks;
            settle();
            editor.apply(editor.getChangeRevision(),[{sheetId:"s",row:1,column:1,value:13}]);
            await new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)));
            calc.dispose();
            return [checks-before,commands,skipped,host.childNodes.length];
          }
        });`,
      },
      bundle: true,
      format: "iife",
      write: false,
      outfile: "worksheet.js",
      minify: true,
      define: { "process.env.NODE_ENV": '"production"' },
    });
    const page = await browser.newPage();
    const errors: Error[] = [];
    page.on("pageerror", (error) => errors.push(error));
    page.setDefaultTimeout(4500);
    try {
      await page.setContent(
        '<main class="dattam-compact"></main><output></output>',
      );
      let bytes = 0;
      for (const file of fixture.outputFiles) {
        if (file.path.endsWith(".css"))
          await page.addStyleTag({ content: file.text });
        else {
          bytes = gzipSync(file.contents).length;
          await page.addScriptTag({ content: file.text });
        }
      }
      await page.context().setOffline(true);
      await interact(page);
      assert.deepEqual(errors, []);
      console.log(
        JSON.stringify({
          scenario: "embed.workbook",
          kind,
          major,
          jsGzip: bytes,
        }),
      );
    } finally {
      await page.close();
    }
  }
}

/** Verify common edit and display features plus final cleanup with a
 * menu action waiting on a host decision as the renderer is removed. */
async function interact(p: Page) {
  const { cell, enter, action } = controls(p);
  const check = action("Check total");
  await check.click();
  const total = p.locator("output");
  assert.equal(await total.innerText(), "38");
  await enter("B2", "9");
  await check.click();
  assert.equal(await total.innerText(), "41");
  await action("Undo").click();
  assert.equal(await cell("B2").innerText(), "6");
  await action("Redo").click();
  await cell("B2").click();
  await cell("B4").click({ modifiers: ["Shift"] });
  await action("Currency").click();
  assert.equal(await cell("B2").innerText(), "$9.00");
  await cell("A1").click();
  await action("Bold").click();
  await cell("B5").dblclick();
  assert.equal(await p.locator("td textarea").count(), 0);
  assert(
    await p
      .getByLabel("Cell value", { exact: true })
      .evaluate((el) => (el as HTMLTextAreaElement).readOnly),
  );
  const divider = p.getByRole("separator", {
    name: "Resize column A",
    exact: true,
  });
  await divider.press("ArrowRight");
  assert.equal(await divider.getAttribute("aria-valuenow"), "116");
  await p.evaluate("window.stopHost(); window.start()");
  await cell("A1").waitFor();
  assert.equal(await cell("B2").innerText(), "$9.00");
  assert.equal(
    await cell("A1").evaluate((el) => getComputedStyle(el).fontWeight),
    "700",
  );
  assert.equal(await divider.getAttribute("aria-valuenow"), "108");
  await p.evaluate("window.defer=true");
  await check.click();
  await p.evaluate("window.stopHost(); window.stopHost()");
  assert.deepEqual(await p.evaluate("window.finish()"), [0, 2, 1, 0]);
}

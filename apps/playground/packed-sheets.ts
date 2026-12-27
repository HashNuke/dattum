import assert from "node:assert/strict";
import { build } from "esbuild";
import type { Browser } from "playwright";

/** One document, two host frameworks and independent selections. */
export async function checkSheets(browser: Browser, dir: string) {
  const bundle = await build({
    stdin: {
      resolveDir: dir,
      contents: `
import { mountSheets } from "./hosts/sheets.js";
import "@dattum/dom/sheets.css";
window.release = mountSheets(document.querySelector("main"), document.querySelector("aside"));`,
    },
    bundle: true,
    format: "iife",
    write: false,
    outfile: "sheets.js",
  });
  const page = await browser.newPage({ viewport: { width: 320, height: 480 } });
  page.setDefaultTimeout(5000);
  const errors: Error[] = [];
  page.on("pageerror", (e) => errors.push(e));
  try {
    await page.setContent("<main></main><aside></aside>");
    for (const file of bundle.outputFiles)
      if (file.path.endsWith(".css"))
        await page.addStyleTag({ content: file.text });
      else await page.addScriptTag({ content: file.text });
    const direct = page.locator("main"),
      component = page.locator("aside");
    const selected = (host: typeof direct) =>
      host.getByRole("button", { pressed: true }).innerText();
    await component.getByRole("button", { name: "Add sheet" }).click();
    assert.equal(await selected(direct), "Sales");
    assert.equal(await selected(component), "Sheet 1");
    assert.equal(
      await direct
        .getByRole("navigation")
        .evaluate((nav) => getComputedStyle(nav).display),
      "flex",
    );
    await direct.getByRole("button", { name: "All sheets" }).click();
    await page.getByRole("combobox").fill("Sheet");
    await page.keyboard.press("Enter");
    assert.equal(await selected(direct), "Sheet 1");
    await direct.getByRole("button", { name: "Add sheet" }).click();
    assert.equal(await selected(direct), "Sheet 2");
    assert.equal(await selected(component), "Sheet 1");
    await component.getByRole("button", { name: "All sheets" }).click();
    await page.getByRole("dialog").waitFor();
    await page.evaluate("window.release()");
    assert.equal(await page.locator("nav,dialog").count(), 0);
    assert.deepEqual(errors, []);
  } finally {
    await page.close();
  }
}

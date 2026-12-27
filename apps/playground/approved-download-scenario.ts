import assert from "node:assert/strict";
import { readFile, writeFile } from "node:fs/promises";
import { join } from "node:path";
import type { Browser } from "playwright";
import { strFromU8, unzipSync } from "fflate";
import { checkWriterDialect } from "../../packages/xlsx/writer-contract.js";
import { controls } from "./line-controls.js";
import { fileAction } from "./starter-scenario.js";

/** Only an explicit answer may produce bytes. Inspect those bytes before
 * reopening the actual download and showing the only hidden worksheet. */
export async function exerciseApprovedDownloads(
  browser: Browser,
  base: string,
) {
  for (const blank of [false, true]) {
    for (const dialect of ["strict", "transitional"] as const) {
      const page = await browser.newPage({
        viewport: blank
          ? { width: 320, height: 568 }
          : { width: 1240, height: 800 },
        hasTouch: blank,
      });
      const downloads: string[] = [],
        errors: Error[] = [];
      page.on("pageerror", (e) => errors.push(e));
      page.on("download", (file) => downloads.push(file.suggestedFilename()));
      const { menu, cell, enter, formula } = controls(page);
      const button = (name: string) =>
        page.getByRole("button", { name, exact: true });
      const active = (name: string) =>
        page
          .getByRole("button", { name, exact: true, pressed: true })
          .waitFor();
      const shown = blank ? "Sheet 1" : "Inventory";
      const hidden = blank ? "Sheet 2" : "Sales";
      try {
        page.setDefaultTimeout(7500);
        await page.goto(new URL("spreadsheet/", base).href);
        await active("Sales");
        await cell("A1").waitFor();
        const requests: string[] = [];
        page.on("request", (r) => {
          if (/^https?:/.test(r.url())) requests.push(r.url());
        });
        await page.context().setOffline(true);
        if (blank) {
          await fileAction(page, "New blank workbook");
          await active(shown);
          await enter("A1", "Main");
          await button("Add sheet").tap();
          await active(hidden);
          await enter("A1", "PrivateTag");
          await enter("B1", "3");
          await enter("C1", "=B1*2");
          assert.equal(await cell("C1").innerText(), "6");
        }
        await menu("View").click();
        await menu("Hide sheet").click();
        await active(shown);

        const strict = dialect === "strict";
        const name =
          "hidden-" + (blank ? "blank" : "sample") + "-" + dialect + ".xlsx";
        await fileAction(
          page,
          strict ? "Download Strict XLSX" : "Download XLSX",
        );
        const dialog = page.getByRole("dialog", {
          name: "Download hidden sheets?",
        });
        await dialog.waitFor();
        assert.match(await dialog.innerText(), new RegExp(shown));
        assert.doesNotMatch(
          await dialog.ariaSnapshot(),
          /PrivateTag|Sales|Sheet 2/,
        );
        const accept = dialog.getByRole("button", {
          name: "Download",
          exact: true,
        });
        const [download] = await Promise.all([
          page.waitForEvent("download"),
          blank ? accept.tap() : accept.press("Enter"),
        ]);
        await dialog.waitFor({ state: "detached" });
        await page.locator("td:focus").waitFor();
        assert.equal(
          download.suggestedFilename(),
          strict ? "Spreadsheet-strict.xlsx" : "Spreadsheet.xlsx",
        );
        const bytes = await readFile(await download.path());
        checkWriterDialect(bytes, dialect);
        const parts = unzipSync(bytes);
        assert("xl/styles.xml" in parts);
        const xml = (path: string) => strFromU8(parts["xl/" + path + ".xml"]);
        const wb = xml("workbook");
        const index = blank ? 0 : 1;
        assert(
          wb.includes(
            '<workbookView firstSheet="' +
              index +
              '" activeTab="' +
              index +
              '"/>',
          ),
        );
        assert(
          wb.includes(
            '<sheet name="' +
              hidden +
              '" state="hidden" sheetId="' +
              (2 - index) +
              '"',
          ),
        );
        const visibleXml = xml("worksheets/sheet" + (index + 1));
        const hiddenXml = xml("worksheets/sheet" + (2 - index));
        if (!blank) {
          // Resolve the cell's actual style. The writer may renumber styles
          // when other example cells change.
          const code = await page.evaluate(
            ({ sheet, styles }) => {
              const parser = new DOMParser();
              const style = parser
                .parseFromString(sheet, "application/xml")
                .querySelector('c[r="E2"]')
                ?.getAttribute("s");
              if (!style) return;
              const formats = parser.parseFromString(styles, "application/xml");
              const id = formats
                .querySelectorAll("cellXfs > xf")
                .item(Number(style))
                ?.getAttribute("numFmtId");
              return formats
                .querySelector('numFmt[numFmtId="' + id + '"]')
                ?.getAttribute("formatCode");
            },
            { sheet: hiddenXml, styles: xml("styles") },
          );
          assert.equal(code, '"$"#,##0.00');
        }
        assert(visibleXml.includes('tabSelected="1"'));
        assert(!hiddenXml.includes("tabSelected"));
        assert(hiddenXml.includes(blank ? ">PrivateTag<" : ">Coffee<"));
        assert(
          hiddenXml.includes(blank ? "<f>B1*2</f></c>" : "<f>C2*D2</f></c>"),
        );
        if (process.env.DATTUM_OUTPUT)
          await writeFile(join(process.env.DATTUM_OUTPUT, name), bytes);

        const [picker] = await Promise.all([
          page.waitForEvent("filechooser"),
          fileAction(page, "Open XLSX"),
        ]);
        await picker.setFiles({
          name,
          buffer: bytes,
          mimeType: "application/octet-stream",
        });
        await page.getByRole("main", { name, exact: true }).waitFor();
        await active(shown);
        assert.equal(await button(hidden).count(), 0);
        await menu("View").click();
        await menu("Hidden sheets").click();
        const search = page.getByRole("combobox", {
          name: "Search hidden sheets",
        });
        await search.fill(hidden);
        await search.press("Enter");
        await button(hidden).click();
        await active(hidden);
        assert.equal(
          await cell("A1").innerText(),
          blank ? "PrivateTag" : "Region",
        );
        assert.equal(
          await cell(blank ? "B1" : "C2").innerText(),
          blank ? "3" : "2",
        );
        await formula(blank ? "C1" : "E2", blank ? "B1*2" : "C2*D2");
        // The import viewer displays source when no cached result exists.
        // Recalculated values are checked in an independent spreadsheet.
        assert.equal(
          await cell(blank ? "C1" : "E2").innerText(),
          blank ? "=B1*2" : "=C2*D2",
        );
        await page.getByRole("button", { name: /^Review import/ }).click();
        await page.getByRole("group", { name: "Source workbook" }).waitFor();
        assert(await button("Download data-only copy").isDisabled());
        assert.equal(await button("Check edited copy").count(), 0);
        const [original] = await Promise.all([
          page.waitForEvent("download"),
          button("Download original").click(),
        ]);
        assert.deepEqual(await readFile(await original.path()), bytes);
        assert.equal(downloads.length, 2);
        assert.deepEqual(requests, []);
        assert.deepEqual(errors, []);
      } finally {
        await page.close();
      }
    }
  }
}

/** A failing formula on the hidden worksheet must not leak a label or
 * value into a status announcement, a dialog or a control name. */
export async function exerciseHiddenFailure(browser: Browser, base: string) {
  const page = await browser.newPage();
  const downloads: string[] = [],
    requests: string[] = [],
    errors: Error[] = [];
  page.on("pageerror", (error) => errors.push(error));
  page.on("download", (file) => downloads.push(file.suggestedFilename()));
  const { cell, enter, menu } = controls(page);
  try {
    page.setDefaultTimeout(5000);
    await page.goto(new URL("spreadsheet/", base).href);
    await cell("A1").waitFor();
    page.on("request", (r) => {
      if (/^https?:/.test(r.url())) requests.push(r.url());
    });
    await page.context().setOffline(true);
    await fileAction(page, "New blank workbook");
    await page.getByRole("button", { name: "Add sheet", exact: true }).click();
    await page
      .getByRole("button", { name: "Sheet 2", pressed: true })
      .waitFor();
    await enter("A1", "PrivateTag");
    await enter("B1", "=SUM(A2:A3)+1");
    assert.equal(await cell("B1").innerText(), "1");
    await menu("View").click();
    await menu("Hide sheet").click();
    await page
      .getByRole("button", { name: "Sheet 1", pressed: true })
      .waitFor();
    for (const name of ["Download XLSX", "Download Strict XLSX"]) {
      await fileAction(page, name);
      const failure = page.getByText(
        /Cannot safely export cell B1 on a hidden worksheet/,
      );
      await failure.waitFor();
      assert.match(await failure.innerText(), /outside the XLSX subset/);
      assert.equal(await page.getByRole("dialog").count(), 0);
      const messages = page.locator(
        '[role="alert"],[role="status"],[aria-live]',
      );
      assert.doesNotMatch(
        (await messages.allTextContents()).join(" "),
        /Sheet 2|PrivateTag|A2:A3/,
      );
      assert.doesNotMatch(
        await page.locator("body").ariaSnapshot(),
        /Sheet 2|PrivateTag|A2:A3/,
      );
      assert.deepEqual(downloads, []);
      await cell("A2").click();
      await failure.waitFor({ state: "detached" });
      await cell("A1").click();
    }
    assert.deepEqual(requests, []);
    assert.deepEqual(errors, []);
    assert.deepEqual(downloads, []);
  } finally {
    await page.close();
  }
}

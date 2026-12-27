import assert from "node:assert/strict";
import { readFile, writeFile } from "node:fs/promises";
import { join } from "node:path";
import { strFromU8, strToU8, unzipSync } from "fflate";
import type { Browser, Locator } from "playwright";
import { holdDelivery } from "./recovery-scenario.js";
import { controls } from "./line-controls.js";
import { fileAction } from "./starter-scenario.js";

const book = "xl/workbook.xml",
  sheet = "xl/worksheets/sheet1.xml";

/** Establish the expected uncompressed package directly from the synthetic
 * XML, independently of the Dattum importer and writer. */
export function checkArchive(
  original: Buffer,
  edited: Buffer,
  typed: boolean | "inline",
) {
  const expected = unzipSync(new Uint8Array(original));
  expected[book] = strToU8(
    strFromU8(expected[book]).replace(
      "</sheets>",
      '</sheets><calcPr fullCalcOnLoad="1"/>',
    ),
  );
  let xml = strFromU8(expected[sheet]).replace("</f><v>10</v>", "</f>");
  if (typed === "inline") {
    xml = xml
      .replace(
        "<t>http://purl.oclc.org/ooxml/spreadsheetml/main</t>",
        "<t>Café &amp; &lt;Tea&gt; 🫖</t>",
      )
      .replace(
        "<t>http://schemas.openxmlformats.org/spreadsheetml/2006/main</t>",
        "<t>=1+1&#10;_x005F_x0041_</t>",
      );
  } else
    xml = typed
      ? xml
          .replace("<v>1</v>", "<v>0</v>")
          .replace("<v>0.125</v>", "<v>0.25</v>")
      : xml.replace("<v>5</v>", "<v>8</v>");
  expected[sheet] = strToU8(xml);
  assert.deepEqual(unzipSync(new Uint8Array(edited)), expected);
}

/** Work offline through File and the focused example. A phone and a desktop
 * cover the two source vocabularies with and without Office annotations. */
export async function exercisePreservation(browser: Browser, base: string) {
  for (const touch of [true, false])
    for (const main of [true, false]) {
      const page = await browser.newPage({
        viewport: { width: touch ? 375 : 1240, height: 800 },
        hasTouch: touch,
      });
      page.setDefaultTimeout(6000);
      const errors: Error[] = [],
        requests: string[] = [],
        downloads: string[] = [];
      const { cell } = controls(page);
      const button = (name: string) =>
        page.getByRole("button", { name, exact: true });
      const activate = (l: Locator) => (touch ? l.tap() : l.click());
      const group = page.getByRole("group", { name: "Edited copy" });
      const status = group.getByRole("status");
      const check = button("Check edited copy"),
        confirm = button("Download edited copy");
      const dialog = page.getByRole("dialog", { name: "Import details" });
      const review = async () => {
        if (main)
          await activate(page.getByRole("button", { name: /^Review import/ }));
        await check.waitFor();
      };
      const close = async () => {
        if (main) {
          await activate(
            dialog.getByRole("button", { name: "Close", exact: true }),
          );
          await dialog.waitFor({ state: "detached" });
        }
      };
      const edit = async (at: string, text: string) => {
        const target = cell(at);
        await target.dblclick();
        const inline = target.locator("textarea");
        await inline.fill(text);
        await inline.press("Enter");
      };
      const download = async (target: Locator) => {
        const [file] = await Promise.all([
          page.waitForEvent("download"),
          activate(target),
        ]);
        return readFile(await file.path());
      };
      const dialect = main ? "strict" : "transitional";
      const metadata = touch === main;
      const name = (metadata ? "metadata-" : "dialect-") + dialect + ".xlsx";
      const input = await readFile("packages/xlsx/fixtures/" + name);
      try {
        page.on("pageerror", (error) => errors.push(error));
        page.on("download", (file) => downloads.push(file.suggestedFilename()));
        await page.goto(
          new URL(main ? "spreadsheet/" : "demos/workbooks/", base).href,
        );
        if (main) await cell("A1").waitFor();
        else await page.getByText("Ready for offline use").waitFor();
        page.on("request", (r) => {
          if (/^https?:/.test(r.url())) requests.push(r.url());
        });
        await page.context().setOffline(true);
        const payload = {
          name,
          buffer: input,
          mimeType: "application/octet-stream",
        };
        if (main) {
          const [picker] = await Promise.all([
            page.waitForEvent("filechooser"),
            fileAction(page, "Open XLSX"),
          ]);
          await picker.setFiles(payload);
          await page.getByRole("main", { name, exact: true }).waitFor();
        } else if (metadata) {
          await activate(button("Open metadata sample"));
          await page
            .locator(".file-bar")
            .getByText(/Change A2 to Tea and B1 to 8.*Check edited copy/)
            .waitFor();
        } else
          await page
            .locator('input[type="file"]')
            .first()
            .setInputFiles(payload);
        await button("Orders").waitFor();
        await edit("B1", "8");
        assert.equal(await cell("C1").innerText(), "Stale");
        await activate(button("Undo"));
        await review();
        await activate(check);
        await status.getByText(/No changes to save/).waitFor();
        assert.equal(await confirm.count(), 0);
        await close();
        await activate(button("Redo"));
        await edit("A2", " Tea");
        await activate(cell("B1"));
        await review();
        await activate(check);
        await status.getByText(/A2 starts or ends with whitespace/).waitFor();
        assert.equal(await confirm.count(), 0);
        const locate = button("Go to A2");
        if (touch) await locate.tap();
        else await locate.press("Enter");
        await dialog.waitFor({ state: "detached" });
        const landing = await cell("A2").evaluate((el) => {
          const { left, top, right, bottom } = el.getBoundingClientRect();
          return {
            focused: el === document.activeElement,
            visible:
              top >= 0 &&
              left >= 0 &&
              right <= innerWidth &&
              bottom <= innerHeight,
            interactive: el.contains(
              document.elementFromPoint((left + right) / 2, (top + bottom) / 2),
            ),
          };
        });
        assert.deepEqual(
          landing,
          { focused: true, visible: true, interactive: true },
          "Return to A2 on " +
            (main ? "spreadsheet" : "workbook demo") +
            " (" +
            (touch ? "touch" : "keyboard") +
            ")",
        );
        await activate(button("Undo"));
        // Adding a cell still requires a different export path.
        await edit("C2", "Tea");
        await review();
        await activate(check);
        await status
          .getByText(/existing numbers, booleans and plain text/)
          .waitFor();
        assert.equal(await confirm.count(), 0);
        assert.deepEqual(downloads, []);
        assert.deepEqual(await download(button("Download original")), input);
        await close();
        await activate(button("Undo"));
        assert.equal(await cell("B1").innerText(), "8");
        await review();
        if (main) {
          // A delayed answer grows the dialog after focus has moved on.
          const delivery = await holdDelivery(page);
          await check.press("Enter");
          await page.waitForFunction((job) => job.ready, delivery);
          await page.keyboard.press("Tab");
          const next = button("Download data-only copy");
          assert(await next.evaluate((el) => el === document.activeElement));
          await delivery.evaluate((job) => job.replay());
          await delivery.dispose();
          await confirm.waitFor();
          assert(
            await next.evaluate((el) => {
              const { left, top, width, height } = el.getBoundingClientRect();
              return (
                el === document.activeElement &&
                document.elementFromPoint(
                  left + width / 2,
                  top + height / 2,
                ) === el
              );
            }),
            "A delayed reply must leave the focused download option visible",
          );
        } else {
          await activate(check);
          await confirm.waitFor();
        }
        if (main) {
          await close();
          await review();
          assert.equal(await confirm.count(), 0);
        } else {
          await cell("B1").dblclick();
          const input = cell("B1").locator("textarea");
          await input.fill("9");
          assert.equal(await confirm.count(), 0);
          await input.press("Escape");
          await status.getByText(/review expired/).waitFor();
        }
        for (const typed of [false, true]) {
          if (typed) {
            await close();
            await edit("B1", "5");
            await edit("D1", "FALSE");
            await edit("E1", "0.25");
            await review();
          }
          if (touch) await activate(check);
          else await check.press("Enter");
          await confirm.waitFor();
          assert.equal(downloads.length, typed ? 2 : 1);
          const copy = await status.innerText();
          assert.match(
            copy,
            typed ? /2 cells changed on 1 sheet/ : /1 cell changed on 1 sheet/,
          );
          assert.match(copy, /1 saved formula result removed/);
          assert.equal(
            copy.includes("file location and document IDs"),
            metadata,
          );
          assert(
            await status.evaluate(
              (el) =>
                el.scrollHeight <= el.clientHeight + 1 &&
                el.scrollWidth <= el.clientWidth + 1,
            ),
            "The full review must fit without its own scroll area",
          );
          assert(
            await page.evaluate(
              () => document.documentElement.scrollWidth <= innerWidth + 1,
            ),
          );
          if (!touch) {
            await page.keyboard.press("Tab");
            assert(
              await confirm.evaluate((el) => el === document.activeElement),
            );
          }
          const result = await download(confirm);
          checkArchive(input, result, typed);
          assert.equal(
            downloads.at(-1),
            main ? "workbook-edited-strict.xlsx" : "workbook-edited.xlsx",
          );
          await status.getByText(/Download started/).waitFor();
          assert.equal(await confirm.count(), 0);
          if (process.env.DATTUM_OUTPUT)
            await writeFile(
              join(
                process.env.DATTUM_OUTPUT,
                (typed ? "typed-" : "number-") + name,
              ),
              result,
            );
        }
        await close();
        await edit("D1", "TRUE");
        await edit("E1", "0.125");
        // A2 can be outside the mounted columns after changing E1 on a phone.
        const jump = page.getByRole("textbox", {
          name: main ? "Name box" : "Go to cell",
          exact: true,
        });
        await activate(jump);
        await jump.fill("A2");
        await jump.press("Enter");
        await edit("A2", "Café & <Tea> 🫖");
        await edit("B2", "=1+1\n_x0041_");
        await review();
        await activate(check);
        await confirm.waitFor();
        assert.match(await status.innerText(), /2 cells changed on 1 sheet/);
        const inline = await download(confirm);
        checkArchive(input, inline, "inline");
        const saved = "inline-" + name;
        if (process.env.DATTUM_OUTPUT)
          await writeFile(join(process.env.DATTUM_OUTPUT, saved), inline);
        assert.deepEqual(await download(button("Download original")), input);
        await close();
        const [picker] = await Promise.all([
          page.waitForEvent("filechooser"),
          main ? fileAction(page, "Open XLSX") : activate(button("Open XLSX")),
        ]);
        await picker.setFiles({ ...payload, name: saved, buffer: inline });
        if (main)
          await page.getByRole("main", { name: saved, exact: true }).waitFor();
        else await page.getByText(saved, { exact: true }).first().waitFor();
        assert.equal(await cell("A1").innerText(), "Coffee");
        assert.equal(await cell("A2").textContent(), "Café & <Tea> 🫖");
        assert.equal(await cell("B2").textContent(), "=1+1 ↵ _x0041_");
        await cell("B2").dblclick();
        const text = cell("B2").locator("textarea");
        assert.equal(await text.inputValue(), "=1+1\n_x0041_");
        await text.press("Escape");
        await activate(jump);
        await jump.fill("E1");
        await jump.press("Enter");
        assert.equal(await cell("E1").innerText(), "12.50%");
        assert.deepEqual(errors, []);
        assert.deepEqual(requests, []);
      } finally {
        await page.close();
      }
    }
}

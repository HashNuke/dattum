import { readFile } from "node:fs/promises";
import { join } from "node:path";
import { strFromU8, unzipSync } from "fflate";
import assert from "node:assert/strict";
import type { Browser, Locator } from "playwright";
import { fileAction } from "./starter-scenario.js";
import { controls } from "./line-controls.js";

/** Compare the worksheet, imported metadata, and the unchanged original
 * using the built-in sample or a real local picker. No network after load. */
export async function exerciseCompatibility(browser: Browser, base: string) {
  for (const touch of [false, true]) {
    const page = await browser.newPage({
      viewport: { width: touch ? 375 : 1240, height: 800 },
      hasTouch: touch,
    });
    page.setDefaultTimeout(6000);
    const errors: Error[] = [],
      requests: string[] = [];
    const activate = (l: Locator) => (touch ? l.tap() : l.click());
    const button = (name: string) =>
      page.getByRole("button", { name, exact: true });
    const { cell } = controls(page);
    const fixture = (name: string) =>
      "packages/xlsx/fixtures/" + name + ".xlsx";
    try {
      page.on("pageerror", (e) => errors.push(e));
      for (const editor of [false, true]) {
        await page.goto(
          new URL(editor ? "spreadsheet/" : "demos/workbooks/", base).href,
        );
        if (editor) await cell("A1").waitFor();
        else await page.getByText("Ready for offline use").waitFor();
        const record = (r: { url(): string }) => {
          if (/^https?:/.test(r.url())) requests.push(r.url());
        };
        page.on("request", record);
        await page.context().setOffline(true);
        const sample = fixture(
          editor ? "alternate-strict" : "alternate-transitional",
        );
        if (editor) {
          const [open] = await Promise.all([
            page.waitForEvent("filechooser"),
            fileAction(page, "Open XLSX"),
          ]);
          await open.setFiles(sample);
        } else await activate(button("Open compatibility sample"));
        await button("Orders").waitFor();
        const note = page.getByText(
          /B1 opened as 5 here.*37 in LibreOffice Calc/,
        );
        assert.equal(await note.count(), editor ? 0 : 1);
        assert.equal(await cell("B1").innerText(), "5");
        assert.equal(await cell("C1").innerText(), "10");
        await cell("B1").dblclick();
        const inline = cell("B1").locator("textarea");
        await inline.fill("8");
        await inline.press("Enter");
        assert.equal(await cell("B1").innerText(), "8");
        if (editor)
          await activate(page.getByRole("button", { name: /^Review import/ }));
        const source = page.getByRole("group", { name: "Source workbook" });
        await source
          .getByText("Another app may show different cell values.")
          .waitFor();
        await activate(
          source.getByText("Compatibility details · 1 part", { exact: true }),
        );
        for (const line of [
          "Worksheet · part 7",
          "Used 1 supported version",
          "Used 1 fallback",
          "Skipped 3 alternatives",
        ])
          await source.getByText(line, { exact: true }).waitFor();
        assert(await button("Download data-only copy").isDisabled());
        const [file] = await Promise.all([
          page.waitForEvent("download"),
          activate(button("Download original")),
        ]);
        assert.deepEqual(
          await readFile(await file.path()),
          await readFile(sample),
        );
        assert(
          await source.evaluate((el) => el.scrollWidth <= el.clientWidth + 1),
        );
        assert(
          await page.evaluate(
            () => document.documentElement.scrollWidth <= window.innerWidth + 1,
          ),
        );
        if (editor) {
          await activate(
            page
              .getByRole("dialog", { name: "Import details" })
              .getByRole("button", { name: "Close", exact: true }),
          );
          assert.equal(await cell("B1").innerText(), "8");
        } else {
          await activate(button("Return to sample"));
          // A local file with the same name must not inherit sample claims.
          const picker = page.locator("input[type=file]").first();
          await picker.setInputFiles(sample);
          await button("Orders").waitFor();
          assert.equal(await note.count(), 0);
          await activate(button("Return to sample"));
          await page
            .locator("input[type=file]")
            .first()
            .setInputFiles(fixture("typed-calc"));
          await button("Items").waitFor();
          await activate(
            source.getByText("Compatibility details · 1 part", { exact: true }),
          );
          await source
            .getByText("1 extension stays in the original", { exact: true })
            .waitFor();
          assert.equal(
            await source
              .getByText("Another app may show different cell values.")
              .count(),
            0,
          );
          await page
            .getByText(
              "Workbook extensions are omitted from data-only copies.",
              { exact: true },
            )
            .waitFor();
          assert(await button("Download data-only copy").isEnabled());
          await cell("C2").dblclick();
          const edit = cell("C2").locator("textarea");
          await edit.fill("15");
          await edit.press("Enter");
          assert.equal(await cell("C2").innerText(), "15");
          const [original] = await Promise.all([
            page.waitForEvent("download"),
            activate(button("Download original")),
          ]);
          assert.deepEqual(
            await readFile(await original.path()),
            await readFile(fixture("typed-calc")),
          );
          await activate(button("Download data-only copy"));
          const [copy] = await Promise.all([
            page.waitForEvent("download"),
            activate(button("Confirm download")),
          ]);
          const path = await copy.path();
          const entries = unzipSync(await readFile(path));
          assert.doesNotMatch(strFromU8(entries["xl/workbook.xml"]), /extLst/);
          if (!touch && process.env.DATTAM_OUTPUT)
            await copy.saveAs(
              join(process.env.DATTAM_OUTPUT, "compatibility-copy.xlsx"),
            );
          await picker.setInputFiles(path);
          await source
            .getByText("Compatibility details · 1 part", { exact: true })
            .waitFor({ state: "detached" });
          assert.equal(await cell("C2").innerText(), "15");
          assert.equal(
            await source.getByText(/Compatibility details/).count(),
            0,
          );
        }
        page.off("request", record);
        await page.context().setOffline(false);
      }
      assert.deepEqual(requests, []);
      assert.deepEqual(errors, []);
    } finally {
      await page.close();
    }
  }
}

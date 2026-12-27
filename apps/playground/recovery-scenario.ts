import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import type { Browser, Page } from "playwright";
import { controls } from "./line-controls.js";
import { deferFileRead } from "./local-file-scenario.js";
import { recoveryFiles } from "./recovery-files.js";
import { fileAction } from "./starter-scenario.js";

/** Delay one successful native worker reply so a cancellation or timeout
 * always wins. Capture the old delivery function to replay a queued event. */
export function holdDelivery(page: Page) {
  return page.evaluateHandle(() => {
    const Native = window.Worker;
    const job = {
      ready: false,
      terminations: 0,
      replay(): void {
        throw Error("No saved worker reply");
      },
    };
    window.Worker = class extends Native {
      constructor(...args: ConstructorParameters<typeof Worker>) {
        super(...args);
        window.Worker = Native;
        this.addEventListener(
          "message",
          (event) => {
            event.stopImmediatePropagation();
            if (!event.data.result || !this.onmessage)
              throw Error("Expected workbook");
            const receive = this.onmessage;
            job.replay = () => {
              receive.call(this, event);
            };
            job.ready = true;
          },
          { once: true },
        );
      }
      terminate() {
        job.terminations++;
        super.terminate();
      }
    };
    return job;
  });
}

/** Use the regular File picker, editor and download offline. File reads and
 * worker delivery can be paused in this browser test only. */
export async function exerciseRecovery(browser: Browser, base: string) {
  const valid = "packages/xlsx/fixtures/typed-calc.xlsx";
  const stock = "packages/xlsx/fixtures/stock.xlsx";
  const { incomplete } = recoveryFiles();
  for (const touch of [false, true]) {
    const page = await browser.newPage({
      viewport: { width: touch ? 375 : 1240, height: 800 },
      hasTouch: touch,
    });
    page.setDefaultTimeout(6000);
    const errors: Error[] = [];
    const requests: string[] = [];
    page.on("pageerror", (error) => errors.push(error));
    try {
      await page.clock.install();
      await page.goto(new URL("spreadsheet/", base).href);
      const { cell, label } = controls(page);
      const button = (name: string) =>
        page.getByRole("button", { name, exact: true });
      const activate = (name: string) =>
        touch ? button(name).tap() : button(name).click();
      const sheet = page.locator(".dattum-viewport");
      const inline = page.locator("td textarea");
      const cancelled = page.getByText("Import cancelled.", { exact: true });
      const open = async (input: string | Buffer) => {
        const [picker] = await Promise.all([
          page.waitForEvent("filechooser"),
          fileAction(page, "Open XLSX"),
        ]);
        await picker.setFiles(
          typeof input === "string"
            ? input
            : {
                name: "typed-calc.xlsx",
                buffer: input,
                mimeType: "application/octet-stream",
              },
        );
      };
      const resume = () =>
        page.evaluate(() => document.dispatchEvent(new Event("resume-read")));
      const scroll = () =>
        sheet.evaluate((el) => [el.scrollLeft, el.scrollTop]);
      async function draft(address: string) {
        await cell(address).dblclick();
        await inline.fill("1234");
        await inline.press("ArrowLeft");
        return inline.elementHandle();
      }
      async function retained(
        editor: Awaited<ReturnType<typeof draft>>,
        offset: number[],
      ) {
        assert(
          await editor.evaluate(
            (el) => el.isConnected && el === document.activeElement,
          ),
        );
        assert.equal(await inline.inputValue(), "1234");
        assert.deepEqual(await scroll(), offset);
        assert.equal(
          await inline.evaluate(
            (el) => (el as HTMLTextAreaElement).selectionStart,
          ),
          3,
        );
      }
      // Start in Sales. The File menu intentionally disallows starting a
      // second operation after editing begins, so begin typing during read.
      await deferFileRead(page);
      await open(incomplete);
      await button("Cancel import").waitFor();
      const sales = await draft("C2");
      const initial = await scroll();
      await resume();
      await page
        .getByRole("alert")
        .filter({ hasText: "Could not read this XLSX file" })
        .waitFor();
      await retained(sales, initial);
      await activate("Dismiss");
      await retained(sales, initial);
      await inline.press("Escape");
      assert.equal(await cell("C2").innerText(), "2");
      page.on("request", (r) => {
        if (/^https?:/.test(r.url())) requests.push(r.url());
      });
      await page.context().setOffline(true);
      await open(stock);
      await button("Stock").waitFor();
      // Leave space below the target so dismissing the file status cannot
      // clamp an end-of-sheet scroll offset as the viewport grows.
      await label.fill("B200");
      await label.press("Enter");
      await cell("B200").waitFor();
      await label.fill("B100");
      await label.press("Enter");
      for (const value of ["22", "31"]) {
        await cell("B100").dblclick();
        await inline.fill(value);
        await inline.press("Enter");
        assert.equal(await cell("B100").innerText(), value);
      }
      await activate("Undo");
      assert.equal(await cell("B100").innerText(), "22");
      async function assertNoPendingCopy() {
        const file = page.getByRole("menuitem", { name: "File", exact: true });
        await file.click();
        assert.equal(
          await page
            .getByRole("menuitem", { name: /Switch to typed-calc/ })
            .count(),
          0,
        );
        await page.keyboard.press("Escape");
        await page.keyboard.press("Escape");
      }
      async function originalDownload() {
        await fileAction(page, "Import details and downloads");
        const [download] = await Promise.all([
          page.waitForEvent("download"),
          activate("Download original"),
        ]);
        assert.deepEqual(
          await readFile(await download.path()),
          await readFile(stock),
        );
        await page
          .getByRole("dialog", { name: "Import details" })
          .getByRole("button", { name: "Close", exact: true })
          .click();
      }
      for (const mode of [
        "read",
        "decode",
        "timeout",
        "incomplete",
        "ready",
      ] as const) {
        const hold =
          mode === "decode" || mode === "timeout"
            ? await holdDelivery(page)
            : undefined;
        if (!hold) await deferFileRead(page);
        await open(mode === "incomplete" ? incomplete : valid);
        if (hold) await page.waitForFunction((job) => job.ready, hold);
        await button("Cancel import").waitFor();
        const active = await draft("B100");
        const offset = await scroll();
        assert(offset[1] > 0);
        if (mode === "read" || mode === "decode") {
          await activate("Cancel import");
          await cancelled.waitFor();
          if (!hold) await resume();
        } else if (mode === "timeout") {
          await page.clock.fastForward(60001);
          await page
            .getByRole("alert")
            .filter({ hasText: "timed out" })
            .waitFor();
          await retained(active, offset);
        } else {
          await resume();
          if (mode === "incomplete")
            await page
              .getByRole("alert")
              .filter({ hasText: "Could not read this XLSX file" })
              .waitFor();
          else await page.getByText("typed-calc.xlsx is ready.").waitFor();
          await retained(active, offset);
        }
        if (hold) {
          assert.equal(await hold.evaluate((job) => job.terminations), 1);
          await hold.evaluate((job) => job.replay());
          await hold.dispose();
        }
        if (mode === "ready") {
          await activate("Switch workbook");
          await button("Items").waitFor();
          assert.equal(await cell("A1").innerText(), "Café");
          await fileAction(page, "Switch to stock.xlsx");
          await button("Stock").waitFor();
          assert.equal(
            await page.getByLabel("Cell value", { exact: true }).inputValue(),
            "1234",
          );
          await page.keyboard.press("Escape");
        } else {
          await activate("Dismiss");
          await retained(active, offset);
          await inline.press("Escape");
        }
        if (mode !== "ready") {
          await assertNoPendingCopy();
        }
        assert.equal(await label.inputValue(), "B100");
        assert.equal(await cell("B100").innerText(), "22");
        await activate("Redo");
        assert.equal(await cell("B100").innerText(), "31");
        await activate("Undo");
        assert.equal(await cell("B100").innerText(), "22");
        if (mode === "incomplete" || mode === "ready") await originalDownload();
      }
      assert.deepEqual(requests, []);
      assert.deepEqual(errors, []);
    } finally {
      await page.close();
    }
  }
}

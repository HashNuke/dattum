import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { build } from "esbuild";
import type { Browser } from "playwright";
import { largeFixture } from "./src/bench/large-fixture.js";
import { mixedMetadata } from "./office-files.js";
import { recoveryFiles } from "./recovery-files.js";

type Consumer = Pick<
  typeof import("@dattum/xlsx"),
  "importXlsx" | "inputLimit"
> &
  Pick<typeof import("@dattum/core"), "storedCells" | "address">;

/** Exercise the installed codec in real workers, including the public job
 * deadline. The interactive picker has a separate controlled timeout test. */
export async function checkRecovery(browser: Browser, dir: string) {
  const bundle = await build({
    stdin: {
      resolveDir: dir,
      contents:
        'export {importXlsx, inputLimit} from "@dattum/xlsx"; export {storedCells,address} from "@dattum/core";',
    },
    format: "iife",
    globalName: "workbooks",
    bundle: true,
    write: false,
    target: "es2022",
  });
  const page = await browser.newPage();
  const errors: Error[] = [];
  page.on("pageerror", (e) => errors.push(e));
  try {
    await page.context().setOffline(true);
    await page.setContent('<input type="file">');
    await page.addScriptTag({ content: bundle.outputFiles[0].text });
    const { original, truncated, missing, incomplete } = recoveryFiles();
    const calc = readFileSync(
      new URL("../../packages/xlsx/fixtures/typed-calc.xlsx", import.meta.url),
    );
    const large = Buffer.from(largeFixture(50000));
    async function read(
      buffer: Buffer,
      mode: "normal" | "cancel" | "timeout" | "limit" = "normal",
    ) {
      await page.locator("input").setInputFiles({
        buffer,
        name: "input.xlsx",
        mimeType: "application/octet-stream",
      });
      const result = await page.evaluate(async (mode) => {
        const { importXlsx, inputLimit, storedCells, address } = (
          window as unknown as { workbooks: Consumer }
        ).workbooks;
        const original =
          mode === "limit"
            ? new ArrayBuffer(inputLimit + 1)
            : await document.querySelector("input")!.files![0].arrayBuffer();
        const before = new Uint8Array(original).slice();
        let starts = 0,
          stops = 0;
        const Native = window.Worker;
        window.Worker = class extends Native {
          constructor(...args: ConstructorParameters<typeof Worker>) {
            super(...args);
            starts++;
          }
          terminate() {
            stops++;
            super.terminate();
          }
        };
        let report;
        try {
          const controller = new AbortController();
          const job = importXlsx(original, {
            signal: controller.signal,
            timeoutMs: mode === "timeout" ? 1 : 10000,
          });
          if (mode === "cancel") controller.abort();
          const { workbook, blocked, compatibility, warnings } = await job;
          report = {
            status: "opened",
            copyBlocked: blocked.length > 0,
            decisions: compatibility?.parts.map((p) => p.blocksCopy),
            hasWarning: warnings.some((w) => w.includes("Office metadata")),
            sheets: workbook.sheets.map((s) => s.name),
            cells: workbook.sheets.map((s) =>
              Object.fromEntries(
                Array.from(storedCells(s), (c) => [address(c), c.value]),
              ),
            ),
          };
        } catch (error) {
          if (!(
            error instanceof Error &&
            error.name === "XlsxError" &&
            "code" in error
          ))
            throw error;
          report = { status: error.code };
        } finally {
          window.Worker = Native;
        }
        const after = new Uint8Array(original);
        return {
          ...report,
          starts,
          stops,
          unchanged:
            after.length === before.length &&
            after.every((n, i) => n === before[i]),
        };
      }, mode);
      assert(result.unchanged);
      assert.equal(result.starts, mode === "limit" ? 0 : 1);
      assert.equal(result.stops, result.starts);
      return result;
    }
    const control = await read(original);
    assert("cells" in control);
    assert.deepEqual(control.sheets, ["Stock", "Orders", "Empty"]);
    assert.equal(control.cells[0].A1, "Coffee");
    assert.equal(control.cells[1].B2, 17);
    assert.deepEqual(control.cells[1].C2, { formula: "B2*2" });
    for (const dialect of ["strict", "transitional"]) {
      const base = readFileSync(
        new URL(
          "../../packages/xlsx/fixtures/metadata-" + dialect + ".xlsx",
          import.meta.url,
        ),
      );
      for (const [buffer, blocked] of [
        [base, false],
        [mixedMetadata(base), true],
      ] as const) {
        const result = await read(buffer);
        assert("cells" in result);
        assert.deepEqual(result.sheets, ["Orders"]);
        assert.equal(result.cells[0].B1, 5);
        assert.deepEqual(result.cells[0].C1, { formula: "B1*2", cached: 10 });
        assert.equal(result.copyBlocked, blocked);
        assert.deepEqual(result.decisions, [false, false, blocked]);
        assert.equal(result.hasWarning, true);
      }
    }
    const cases = [
      [truncated, "normal", "corrupt"],
      [missing, "normal", "corrupt"],
      [incomplete, "normal", "corrupt"],
      [original, "limit", "limit"],
      [large, "timeout", "timeout"],
      [large, "cancel", "cancelled"],
    ] as const;
    for (const [bytes, mode, expected] of cases) {
      const failure = await read(bytes, mode);
      assert.equal(failure.status, expected);
      const retry = await read(calc);
      assert("cells" in retry);
      assert.deepEqual(retry.sheets, ["Items", "Spare"]);
      assert.equal(retry.cells[0].A1, "Café");
      assert.equal(retry.cells[0].C2, 12);
      assert.deepEqual(retry.cells[0].D2, { formula: "C2*2", cached: 24 });
    }
    assert.deepEqual(errors, []);
    console.log(
      "Offline XLSX worker control, six interruptions and six recoveries passed",
    );
  } finally {
    await page.close();
  }
}

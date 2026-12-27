import { chromium } from "playwright";
import { preview } from "vite";
import assert from "node:assert/strict";
import { parseArgs } from "node:util";
import { cpus, totalmem, platform } from "node:os";
import { readFile, writeFile } from "node:fs/promises";
import { largeFixture } from "./src/bench/large-fixture.ts";
import { revision } from "./revision.ts";

const { values } = parseArgs({
  options: {
    rows: { type: "string" },
    out: { type: "string" },
    dialect: { type: "string" },
    archive: { type: "string" },
    "row-hints": { type: "boolean" },
    "office-row-heights": { type: "boolean" },
  },
});
const rowHints = !!values["row-hints"];
const office = !!values["office-row-heights"];
if (office && rowHints)
  throw RangeError("Choose either --row-hints or --office-row-heights");
if (rowHints && values.dialect !== undefined)
  throw RangeError("Row hints block data-only copies. Omit --dialect.");
const dialect = values.dialect ?? "transitional";
if (dialect !== "transitional" && dialect !== "strict")
  throw RangeError("Choose transitional or strict");
const label = dialect === "strict" ? "Strict" : "Transitional";
const archive = values.archive;
if (archive !== undefined && archive !== "zip32" && archive !== "zip64")
  throw RangeError("Choose zip32 or zip64 for --archive");
const rows = Number(values.rows ?? 50000);
const buffer = Buffer.from(
  largeFixture(
    rows,
    office ? "office" : rowHints ? "unknown" : "plain",
    archive,
  ),
);
const server = await preview({
  root: "apps/playground",
  preview: { host: "127.0.0.1", port: 43127 },
});
try {
  const browser = await chromium.launch({
    executablePath: process.env.DATTUM_CHROMIUM,
  });
  try {
    const viewport = { width: 1250, height: 800 };
    const page = await browser.newPage({ viewport });
    page.setDefaultTimeout(90000);
    const errors: Error[] = [];
    page.on("pageerror", (error) => errors.push(error));
    const button = (name: string) =>
      page.getByRole("button", { name, exact: true });
    await page.goto(server.resolvedUrls!.local[0] + "demos/workbooks/");
    await page.getByText("Ready for offline use").waitFor();
    await page.context().setOffline(true);
    const input = page.locator("input[type=file]");
    const fixture = {
      name: "benchmark.xlsx",
      mimeType:
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      buffer,
    };
    await input.setInputFiles(fixture);
    await page.getByText("Opened locally").waitFor();
    const timings = await page
      .locator("[data-decode-ms]")
      .evaluate((el) => ({ ...el.dataset }));
    const jump = async () => {
      const target = page.getByLabel("Go to cell", { exact: true });
      await target.fill("AZ" + rows);
      await target.press("Enter");
    };
    await jump();
    const active = page.locator("td[aria-selected]");
    assert.equal(await active.innerText(), String(rows * 3));
    const mounted = await page.locator("tbody td").count();
    assert.ok(mounted > 0 && mounted < 500);
    await page.getByLabel("Cell value").fill("-7");
    // Include event dispatch and the next frame with the expected DOM change.
    const editFrameMs = await button("Apply").evaluate(async (button) => {
      const start = performance.now();
      if (!(button instanceof HTMLButtonElement))
        throw Error("Expected Apply button");
      button.click();
      do {
        await new Promise((resolve) => requestAnimationFrame(resolve));
        if (performance.now() - start > 5000) throw Error("Edit timeout");
      } while (
        document.querySelector("td[aria-selected]")?.textContent !== "-7"
      );
      return performance.now() - start;
    });
    assert.equal(await active.innerText(), "-7");
    const scrollFrameMs = await page
      .locator(".sheet-window")
      .evaluate(async (node) => {
        const start = performance.now();
        node.scrollTop = 0;
        node.scrollLeft = 0;
        do {
          await new Promise((resolve) => requestAnimationFrame(resolve));
          if (performance.now() - start > 5000) throw Error("Scroll timeout");
        } while (node.querySelector("td")?.textContent !== "item-1");
        return performance.now() - start;
      });
    await jump();
    assert.equal(await active.innerText(), "-7");
    // Keep ordinary runs free of the optional inspection worker. When
    // comparing archives, inspect only after the edit and scroll timings.
    let inspected: { inspectMs: number; inspectDeliveryMs: number } | undefined;
    if (archive) {
      await button("Inspect file").click();
      const dialog = page.getByRole("dialog", { name: "File contents" });
      const storage =
        archive === "zip64" ? "ZIP64 (directory and 1 entry)" : "ZIP32";
      await dialog.getByText(storage, { exact: true }).waitFor();
      assert.equal(
        await dialog
          .locator("[data-inspect-ms]")
          .getAttribute("data-inspect-status"),
        "indexed",
      );
      inspected = await dialog.locator("[data-inspect-ms]").evaluate((el) => ({
        inspectMs: Number((el as HTMLElement).dataset.inspectMs),
        inspectDeliveryMs: Number(
          (el as HTMLElement).dataset.inspectDeliveryMs,
        ),
      }));
      await button("Close file contents").click();
      await dialog.waitFor({ state: "detached" });
    }
    let exportMs: number | undefined;
    if (rowHints || office) {
      const source = page.getByRole("group", { name: "Source workbook" });
      await source
        .getByText("Compatibility details · 1 part", { exact: true })
        .click();
      await source
        .getByText(
          "Skipped " + rows + (rows === 1 ? " attribute" : " attributes"),
          { exact: true },
        )
        .waitFor();
      assert.equal(
        await button("Download data-only copy").isDisabled(),
        rowHints,
      );
      if (office)
        await page.getByText(/Data-only copies omit Office metadata/).waitFor();
    }
    if (rowHints || office || archive) {
      const [original] = await Promise.all([
        page.waitForEvent("download"),
        button("Download original").click(),
      ]);
      assert.deepEqual(await readFile(await original.path()), buffer);
    }
    if (!rowHints) {
      async function prepareExport() {
        await button("Download data-only copy").click();
        const requested = page.getByRole("radio", { name: label, exact: true });
        if (dialect === "strict") await requested.check();
        assert(await requested.isChecked());
      }
      await prepareExport();
      const [file] = await Promise.all([
        page.waitForEvent("download"),
        button("Confirm download").click(),
      ]);
      exportMs = await page
        .locator("[data-export-ms]")
        .evaluate((el) => Number(el.getAttribute("data-export-ms")));
      if (rows >= 50000) {
        await prepareExport();
        await button("Confirm download").click();
        await button("Cancel export").click();
        await page.getByText("Export cancelled").waitFor();
        assert.equal(await page.locator("[data-export-ms]").count(), 0);
      }
      await input.setInputFiles(await file.path());
      await page
        .getByRole("heading", { name: fixture.name })
        .waitFor({ state: "detached" });
      await page
        .getByRole("group", { name: "Source workbook" })
        .getByText("XLSX " + label, { exact: true })
        .waitFor();
      await jump();
      assert.equal(await active.innerText(), "-7");
    }
    if (rows >= 50000) {
      await input.setInputFiles(fixture);
      await button("Cancel import").click();
      await page.getByText("Import cancelled").waitFor();
      assert.equal(await active.innerText(), "-7");
    }
    assert.deepEqual(errors, []);
    const measurements = {
      decodeMs: Number(timings.decodeMs),
      deliveryMs: Number(timings.deliveryMs),
      firstGridMs: Number(timings.firstGridMs),
      editFrameMs,
      scrollFrameMs,
      ...inspected,
      ...(exportMs === undefined ? {} : { exportMs }),
    };
    for (const value of Object.values(measurements))
      assert.ok(Number.isFinite(value) && value >= 0);
    const json =
      JSON.stringify(
        {
          ...(rowHints
            ? {
                scenario: "xlsx.compatibility",
                ignoredRowAttributes: rows,
                exportBlocked: true,
              }
            : office
              ? {
                  scenario: "xlsx.office-layout",
                  ignoredRowAttributes: rows,
                  exportBlocked: false,
                  outputDialect: dialect,
                }
              : { scenario: "xlsx.roundtrip", outputDialect: dialect }),
          version: 1,
          environment: {
            ...revision(),
            browser: browser.version(),
            viewport,
            platform: platform(),
            cpu: cpus()[0]?.model,
            ram: totalmem(),
          },
          rows,
          columns: 52,
          populatedColumns: 4,
          populatedCells: rows * 4 + 3,
          fileBytes: buffer.length,
          ...(archive ? { inputArchive: archive } : {}),
          mounted,
          peakMemoryBytes: null,
          ...measurements,
          status: "passed",
        },
        null,
        2,
      ) + "\n";
    if (values.out) await writeFile(values.out, json);
    else process.stdout.write(json);
  } finally {
    await browser.close();
  }
} finally {
  await server.close();
}

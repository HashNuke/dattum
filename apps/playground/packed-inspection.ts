import { readFileSync } from "node:fs";
import { resolve } from "node:path";
import { gzipSync } from "node:zlib";
import { build } from "esbuild";
import assert from "node:assert/strict";
import { checkPreservation } from "./packed-preservation.js";
import type { Browser } from "playwright";
import { manyRelationships } from "../../packages/xlsx/inspection-sample.js";

/** Build separate installed consumers. Include the maximum-size graph once
 * and keep the timed part independent from fixture upload to the test page. */
export async function checkInspection(browser: Browser, dir: string) {
  const entry = async (source: string, external: string[] = []) =>
    (
      await build({
        stdin: { contents: source, sourcefile: "consumer.js", resolveDir: dir },
        external,
        write: false,
        bundle: true,
        format: "esm",
        minify: true,
        target: "es2022",
      })
    ).outputFiles[0];
  // Measure only the extra workbook cost above the core already in the host.
  const normal = await entry('export {importXlsx} from "@dattum/xlsx";', [
    "@dattum/core",
  ]);
  const both = await entry(
    'export {importXlsx,exportXlsx} from "@dattum/xlsx";',
    ["@dattum/core"],
  );
  const preservation = await entry(
    'export {preparePreservedXlsx} from "@dattum/xlsx/preserve";',
    ["@dattum/core"],
  );
  const inspector =
    await entry(`import {inspectXlsx} from "@dattum/xlsx/inspect";
 document.querySelector("button").onclick=async()=>{
  const data=await document.querySelector("input").files[0].arrayBuffer();
  const start=performance.now();
  const report=await inspectXlsx(data);
  const end=performance.now();
  document.querySelector("output").value=JSON.stringify({
    durationMs:end-start,inspectMs:report.inspectMs,deliveryMs:report.deliveryMs,
    zip64:report.zip64,frozen:Object.isFrozen(report.zip64),
    reportBytes:report.reportBytes,status:report.status,parts:report.parts.length,
    count:report.linkCount, last:report.connections("package","outgoing",65532)[0]?.id,
    external:report.connections(report.parts.find(p=>p.role==="worksheet").index,"outgoing")[0]?.target
  })
 };`);
  // Confirm the diagnostic still exists in the installed editor before
  // using it to detect a live editor bundled inside any worker string.
  const guard = "Cannot change the editor during validation";
  const editor = await entry(
    'export {createWorkbookEditor} from "@dattum/core";',
  );
  assert(
    editor.text.includes(guard),
    "Update the transaction diagnostic check",
  );
  // Named parser wrappers identify the slower build without
  // minifyIdentifiers in our paired cold-worker benchmark.
  for (const entry of [normal, both, inspector, preservation]) {
    // Core runs separately in the host. A workbook worker must never
    // bundle the live transaction engine just to validate a snapshot.
    assert(
      !entry.text.includes(guard),
      "Editor transaction code reached an offline worker",
    );
    assert(
      !entry.text.includes("node_modules/saxes/"),
      "Use compact CommonJS wrappers in offline workers",
    );
  }
  // These public result fields occur in the corresponding worker strings.
  // Importing the standard codec or the inspector must never bring along
  // the opt-in rewrite program, or vice versa.
  assert(preservation.text.includes("removedCaches"));
  for (const code of [normal, both, inspector])
    assert(!code.text.includes("removedCaches"));
  assert(!preservation.text.includes("sourceSha256"));
  // A reviewed copy never rebuilds a native report or its cache.
  assert(both.text.includes("DattumPivot"));
  assert(!preservation.text.includes("DattumPivot"));
  assert(!normal.text.includes("sourceSha256"));
  assert(inspector.text.includes("sourceSha256"));
  assert(!inspector.text.includes("observedParts"));
  const importGzip = gzipSync(normal.contents).length,
    inspectionGzip = gzipSync(inspector.contents).length;
  const codecGzip = gzipSync(both.contents).length;
  const preservationGzip = gzipSync(preservation.contents).length;
  assert(
    inspectionGzip <= 23000 && preservationGzip <= 54000,
    JSON.stringify({ inspectionGzip, preservationGzip }),
  );
  assert(
    importGzip <= 52000 && codecGzip <= 52000,
    JSON.stringify({ importGzip, codecGzip }),
  );
  // Workbook import and export use the revisioned workbook editor. The
  // standalone initialData grid and its commands belong to other hosts.
  for (const entry of [normal, both])
    assert.doesNotMatch(
      entry.text,
      /Grid dimensions must be positive integers|initialData:|createSpreadsheet/,
      "Standalone string grid bundled in the workbook codec",
    );
  // Pivot export needs calculated table cells. Keep the optional reverse
  // dependency inspector out of the worker shared by import and export.
  for (const entry of [normal, both])
    assert.doesNotMatch(
      entry.text,
      /Invalid dependency query/,
      "Dependency inspector bundled in workbook codec",
    );
  // The reader and writer must share one worker program.
  assert(both.contents.length - normal.contents.length < 2048);
  const requests: string[] = [];
  const page = await browser.newPage();
  try {
    page.setDefaultTimeout(15000);
    const errors: string[] = [];
    page.on("pageerror", (error) => errors.push(error.message));
    page.on("request", (r) => {
      if (/^https?:/.test(r.url())) requests.push(r.url());
    });
    await page.route("https://local.test/**", (r) =>
      r.request().url().endsWith("/host.js")
        ? r.fulfill({ contentType: "text/javascript", body: inspector.text })
        : r.fulfill({
            contentType: "text/html",
            headers: {
              "Content-Security-Policy":
                "default-src 'none'; script-src 'self'; worker-src blob:; connect-src 'none'",
            },
            body: '<input type="file"><button>Inspect</button><output></output><script type="module" src="/host.js"></script>',
          }),
    );
    await page.goto("https://local.test/");
    await page.context().setOffline(true);
    async function inspect(buffer: Buffer) {
      await page.locator("output").evaluate((el) => {
        el.textContent = "";
      });
      await page.locator("input").setInputFiles({
        buffer,
        name: "sample.xlsx",
        mimeType: "application/octet-stream",
      });
      await page.getByText("Inspect", { exact: true }).click();
      await page.locator("output:not(:empty)").waitFor();
      return JSON.parse(await page.locator("output").innerText());
    }
    const fixture = (name: string) =>
      readFileSync(resolve("packages/xlsx/fixtures/" + name + ".xlsx"));
    for (const [name, directory, entries] of [
      ["zip64/python-stream", false, 1],
      ["zip64/Always-stream", true, 7],
      ["zip64/AsNeeded-seek", false, 0],
    ] as const) {
      const result = await inspect(fixture(name));
      assert.equal(result.status, "indexed");
      assert.deepEqual(result.zip64, { directory, entries });
      assert.equal(result.frozen, true);
    }
    assert.equal((await inspect(fixture("calc-catalog"))).external, "external");
    const report = await inspect(
      Buffer.from(manyRelationships(fixture("dialect-strict"))),
    );
    assert.equal(report.status, "indexed");
    assert.equal(report.count, 65536);
    assert.equal(report.parts, 4096);
    assert.equal(report.last, "extra65531");
    assert(report.reportBytes < 8 * 1024 * 1024);
    assert.deepEqual(errors, []);
    assert.deepEqual(requests, [
      "https://local.test/",
      "https://local.test/host.js",
    ]);
    console.log(
      JSON.stringify({
        scenario: "xlsx.inspection",
        importGzip,
        codecGzip,
        inspectionGzip,
        workerHeap: null,
        ...report,
      }),
    );
  } finally {
    await page.close();
  }
  await checkPreservation(browser, dir, preservationGzip);
}

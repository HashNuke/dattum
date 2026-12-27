import { parseArgs } from "node:util";
import { cpus, totalmem } from "node:os";
import { writeFile } from "node:fs/promises";
import { chromium } from "playwright";
import { preview } from "vite";
import { exercisePreservationBenchmark } from "./preserve-benchmark-scenario.js";

const { values } = parseArgs({
  options: {
    rows: { type: "string", default: "50000" },
    kind: { type: "string", default: "values" },
    out: { type: "string" },
    "cancel-check": { type: "boolean" },
  },
});
const rows = Number(values.rows);
if (rows !== 200 && rows !== 50000 && rows !== 100000)
  throw RangeError("Choose 200, 50000 or 100000 rows");
const kind = values.kind;
if (kind !== "values" && kind !== "formulas")
  throw RangeError("Choose values or formulas");
const server = await preview({
  root: "apps/playground",
  preview: { host: "127.0.0.1", port: 43139 },
});
try {
  const browser = await chromium.launch({
    executablePath: process.env.DATTUM_CHROMIUM,
  });
  try {
    const report = await exercisePreservationBenchmark(
      browser,
      server.resolvedUrls!.local[0],
      rows,
      kind,
      values["cancel-check"],
    );
    report.environment.cpu = cpus()[0]?.model ?? null;
    report.environment.memoryBytes = totalmem();
    const json =
      JSON.stringify(
        { ...report, cancellationChecked: !!values["cancel-check"] },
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

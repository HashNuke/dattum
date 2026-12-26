import { parseArgs } from "node:util";
import { cpus, freemem, platform, release } from "node:os";
import { writeFile } from "node:fs/promises";
import { revision } from "./revision.ts";
import { reportsSchema, run, type Options } from "./src/bench/runner.ts";

const string = { type: "string" } as const;
const { values } = parseArgs({
  options: {
    mode: string,
    scenario: string,
    rows: string,
    seed: string,
    out: string,
    suite: string,
    samples: string,
    warmups: string,
    "timeout-ms": string,
  },
});
if (values.suite !== undefined && values.suite !== "core")
  throw Error("Only --suite core is supported");
for (const [key, value] of Object.entries(values))
  if (!value?.trim()) throw Error("Missing value for --" + key);
const rows = Number(values.rows ?? 200);
const environment = {
  ...revision(),
  runtime: process.version,
  target: "node" as const,
  os: platform() + " " + release(),
  locale: Intl.DateTimeFormat().resolvedOptions().locale,
  cpu: cpus()[0]?.model ?? null,
  memoryBytes: freemem(),
  viewport: null,
};
const mode =
  values.mode ?? (values.scenario === "table.sort" ? "table" : "both");
const modes = mode === "both" ? ["spreadsheet", "table"] : [mode];
const reports = [];
for (const current of modes) {
  const options = {
    mode: current,
    scenario: values.scenario ?? "all",
    rows,
    seed: Number(values.seed ?? 42),
    samples: Number(values.samples ?? (rows > 200 ? 3 : 30)),
    warmups: Number(values.warmups ?? (rows > 200 ? 1 : 5)),
    timeoutMs: Number(values["timeout-ms"] ?? 120000),
  } as Options;
  const report = await run(options, environment);
  reports.push(report);
  if (report.cases.some((c) => c.status !== "passed")) process.exitCode = 1;
}
const json = JSON.stringify(reportsSchema.parse(reports), null, 2) + "\n";
if (values.out) await writeFile(values.out, json);
else process.stdout.write(json);

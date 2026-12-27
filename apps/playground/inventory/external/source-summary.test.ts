import { spawnSync } from "node:child_process";
import { fileURLToPath } from "node:url";
import { expect, it } from "vitest";
import { parseSummary } from "./summary.js";
import {
  parseSourceReport,
  sourceReport,
  summarizePairs,
  classify,
} from "./source-summary.js";

const build = {
  revision: "a".repeat(40),
  lockHash: "c".repeat(64),
  dirty: false,
};
const sample = () =>
  sourceReport(
    [
      summarizePairs("gnumeric", [
        ...Array(11).fill({
          kind: "xls",
          original: "outside",
          saved: "unsupported",
          noEligible: false,
        }),
        {
          kind: "xlsx",
          original: "loaded",
          saved: "restricted",
          noEligible: false,
        },
        ...Array(2).fill({
          kind: "xlsx",
          original: "warnings",
          saved: "loaded",
          noEligible: false,
        }),
      ]),
    ],
    build,
  );

it("distinguishes rejection, warnings and editing limits for each input pair", () => {
  const report = sample();
  expect(report.suites[0].pairs).toEqual([
    { kind: "xls", original: "outside", saved: "unsupported", files: 11 },
    { kind: "xlsx", original: "loaded", saved: "restricted", files: 1 },
    { kind: "xlsx", original: "warnings", saved: "loaded", files: 2 },
  ]);
  expect(classify({ status: "loaded", warnings: true, blocked: true })).toBe(
    "restricted-warnings",
  );
  expect(classify({ status: "corrupt" })).toBe("corrupt");
  expect(classify({ status: "timeout" })).toBe("timeout");
  expect(parseSourceReport(JSON.stringify(report))).toEqual(report);
  expect(() => parseSummary(JSON.stringify(report))).toThrow();
});

it("rejects inconsistent evidence, duplicate buckets, extra fields and source leakage", () => {
  for (const patch of [
    { original: "loaded" },
    { files: 10 },
    { saved: "outside" },
    { kind: "generated" },
    { path: "private path" },
    { cases: ["private cases"] },
  ]) {
    const report = sample();
    Object.assign(report.suites[0].pairs[0], patch);
    expect(() => parseSourceReport(JSON.stringify(report))).toThrow(
      /^Choose a valid Dattum source report\.$/,
    );
  }
  for (const change of [
    (s: ReturnType<typeof sample>["suites"][number]) =>
      (s.upstream = "d".repeat(40)),
    (s: ReturnType<typeof sample>["suites"][number]) => (s.noEligible = 1),
    (s: ReturnType<typeof sample>["suites"][number]) =>
      (s.pairs[1] = { ...s.pairs[2], files: 1 }),
  ]) {
    const report = sample();
    change(report.suites[0]);
    expect(() => parseSourceReport(JSON.stringify(report))).toThrow();
  }
  const report = sample();
  expect(() =>
    sourceReport([...report.suites, ...report.suites], build),
  ).toThrow();
  expect(() => sourceReport([], build)).toThrow();
});

it.skipIf(!process.env.DATTUM_GRID_DIR || !process.env.DATTUM_SOURCES_DIR)(
  "loads all native and resaved fixtures in selected suites, excluding unsupported original formats from reader totals",
  () => {
    const result = spawnSync(
      process.execPath,
      [
        "--import",
        "tsx",
        fileURLToPath(new URL("./cli.ts", import.meta.url)),
        "sources",
        "gnumeric",
        "fast-formula-parser",
      ],
      { encoding: "utf8", timeout: 25000 },
    );
    expect(result.status, result.stderr).toBe(0);
    const report = parseSourceReport(result.stdout);
    expect(report.suites.map((s) => s.name)).toEqual([
      "gnumeric",
      "fast-formula-parser",
    ]);
    expect(
      report.suites[0].pairs
        .filter((r) => r.original !== "outside")
        .reduce((n, r) => n + r.files, 0),
    ).toEqual(3);
    expect(
      report.suites[1].pairs.every(
        (r) => r.kind === "generated" && r.original === "outside",
      ),
    ).toBe(true);
    expect(result.stdout).not.toContain(process.env.DATTUM_SOURCES_DIR!);
  },
  30000,
);

it("requires a real reader process for each attempted route", () => {
  for (const route of ["original", "saved"] as const) {
    const report = sample();
    for (const p of report.suites[0].pairs)
      if (p[route] !== "outside") p[route] = "terminated";
    expect(() => parseSourceReport(JSON.stringify(report))).toThrow();
  }
});

it.skipIf(!process.env.DATTUM_GRID_DIR || !process.env.DATTUM_SOURCES_DIR)(
  "snapshots both file batches before the first read",
  async () => {
    const { inventory } = await import("./grid.js");
    const { inspectSources } = await import("./sources.js");
    const [suite] = await inventory(process.env.DATTUM_GRID_DIR!, ["gnumeric"]);
    const run = inspectSources(process.env.DATTUM_SOURCES_DIR!, suite);
    suite.name = "poi";
    const first = suite.workbooks[0];
    first.source.digest = "";
    first.cases.length = 0;
    suite.workbooks.reverse();
    const report = await run;
    expect(report.name).toEqual("gnumeric");
    expect(report.noEligible).toEqual(0);
    expect(() => sourceReport([report], build)).not.toThrow();
  },
  30000,
);

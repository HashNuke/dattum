import { expect, it } from "vitest";
import { measure, rates, distribution, type Batch } from "./measure.js";
import { baseline, parseSummary, replayReport } from "./summary.js";
import type { Scenario } from "./grid.js";

const build = {
  revision: "b".repeat(40),
  lockHash: "c".repeat(64),
  dirty: false,
};
const environment = {
  node: "v24.0.0",
  platform: "linux",
  arch: "x64",
  cpus: 4,
  memoryMiB: 8000,
  elapsedMs: 128,
  started: "2026-01-01T22:00:00.000Z",
};
function row(i: number, functions: string[] = [], skip?: string): Scenario {
  return {
    sheet: "Data",
    id: "id" + i,
    ref: "A" + i,
    functions,
    skip,
    excelValue: 4,
  };
}
const file = { status: "loaded", warnings: true, blocked: false } as const;
const a = "a".repeat(64),
  b = "b".repeat(64);
function example(): Batch[] {
  return [
    {
      source: { digest: a },
      cases: [
        row(1, ["SUM", "IF", "SUM"]),
        row(2),
        row(3, ["IF"]),
        row(4, ["SUM"], "volatile"),
      ],
      result: {
        digest: a,
        load: file,
        file: ["exact", "tolerance", "value"],
        engine: ["exact", "exact", "value"],
        changed: 6,
      },
    },
    {
      source: { digest: b },
      cases: [row(5, ["SUM"]), row(6, ["SUM"], "volatile")],
      result: {
        digest: b,
        load: { status: "unsupported" },
        file: ["load"],
        engine: ["exact"],
        changed: 3,
      },
    },
  ];
}

it("charges all eligible rows and tracks the extra skipped failed-file denominator", () => {
  const value = measure(example());
  expect(value).toMatchObject({
    loads: { loaded: 1, unsupported: 1 },
    warnings: 1,
    blocked: 0,
    changed: 9,
    failedSkips: 1,
    file: { load: 1, exact: 1, tolerance: 1, value: 1 },
    engine: { exact: 3, value: 1 },
  });
  expect(rates(value.file, 4, value.failedSkips)).toEqual({
    exact: 1,
    close: 2,
    strictRate: 0.25,
    closeRate: 0.5,
    charged: 5,
    chargedRate: 0.4,
  });
  expect(value.functions).toHaveLength(3);
  expect(value.functions.find((f) => f.name === "SUM")).toMatchObject({
    eligible: 2,
    file: { exact: 1, load: 1 },
    engine: { exact: 2 },
  });
  expect(value.functions.find((f) => f.name === "IF")).toMatchObject({
    eligible: 2,
    file: { exact: 1, value: 1 },
  });
  expect(JSON.stringify(value)).not.toMatch(/Data|id1|A3/);
});
it("distinguishes the case-weighted rate from the arithmetic mean across suites", () => {
  const first = measure(example());
  const second = measure(example().slice(1));
  const all = distribution(
    [
      { ...first, eligible: 4 },
      { ...second, eligible: 1 },
    ],
    "file",
  );
  expect(all).toMatchObject({
    eligible: 5,
    mean: 0.125,
    strictRate: 0.2,
    closeRate: 0.4,
    charged: 7,
  });
  expect(distribution([{ ...second, eligible: 1 }], "engine")).toMatchObject({
    mean: 1,
    strictRate: 1,
    charged: 1,
  });
});
it("rejects a mismatched measurement, missing outcomes and invalid load categories", () => {
  const batch = example();
  for (const delta of [
    { digest: a },
    { file: [] },
    { engine: [] },
    { file: ["exact"] },
  ]) {
    expect(() =>
      measure([
        batch[0],
        {
          ...batch[1],
          result: { ...batch[1].result, ...delta } as Batch["result"],
        },
      ]),
    ).toThrow();
  }
});
function payload() {
  const first = baseline[0];
  const raw = Array.from({ length: first.files }, (_, i): Batch => {
    const n = i ? 1 : first.eligible - first.files + 1;
    const cases = Array.from({ length: n }, (_, i) => row(i + 1, ["SUM"]));
    if (!i)
      for (let j = 0; j < first.rows - first.eligible; j++)
        cases.push(row(n + j + 1, [], "volatile"));
    return {
      source: { digest: a },
      cases,
      result: {
        digest: a,
        load: file,
        changed: cases.length,
        file: Array(n).fill("exact"),
        engine: Array(n).fill("exact"),
      },
    };
  });
  return replayReport([{ ...first, ...measure(raw) }], build, environment);
}
it("admits aggregate replays only for the pinned reference and balanced totals", () => {
  const report = payload();
  expect(parseSummary(JSON.stringify(report))).toEqual(report);
  const first = report.suites[0];
  const bad = [
    { file: { exact: first.eligible - 1 } },
    { engine: { exact: first.eligible, load: 1 } },
    { file: { interrupted: first.eligible } },
    { loads: { loaded: first.files + 1 } },
    { failedSkips: 1 },
    { blocked: first.files + 1 },
    { loads: { unsupported: first.files } },
    { file: { mystery: first.eligible } },
    { functions: [] },
    { functions: [...first.functions, ...first.functions] },
    { functions: [{ ...first.functions[0], name: "=1" }] },
    { functions: [{ ...first.functions[0], file: { value: first.eligible } }] },
    { functions: [{ ...first.functions[0], eligible: 1 }] },
    { cell: "D4" },
  ];
  for (const change of bad) {
    expect(() =>
      parseSummary(
        JSON.stringify({ ...report, suites: [{ ...first, ...change }] }),
      ),
    ).toThrow(/summary/i);
  }
  for (const change of [
    { clock: "other" },
    { environment: { ...environment, filename: "secret" } },
    { build: { ...build, revision: "bad" } },
    { scoring: "other" },
  ]) {
    expect(() =>
      parseSummary(JSON.stringify({ ...report, ...change })),
    ).toThrow(/summary/i);
  }
});

it("enforces agreement between input, engine and overlapping function counts", () => {
  const report = payload();
  const first = report.suites[0];
  const all = first.eligible;
  const group = first.functions[0];
  const fault = {
    file: { load: all },
    loads: { timeout: first.files },
    failedSkips: first.rows - all,
    changed: 0,
    blocked: 0,
    warnings: 0,
  };
  for (const delta of [
    { ...fault, functions: [{ ...group, file: fault.file }] },
    {
      engine: { unsupported: all },
      functions: [{ ...group, engine: { unsupported: all } }],
    },
    {
      engine: { missing: all },
      functions: [{ ...group, engine: { missing: all } }],
    },
    { functions: [group, { ...group, name: "No function" }] },
    {
      engine: { exact: all - 1, value: 1 },
      file: { exact: all - 1, value: 1 },
      functions: [
        { ...group, eligible: 1, file: { exact: 1 }, engine: { value: 1 } },
        {
          ...group,
          name: "IF",
          engine: { exact: all - 1, value: 1 },
          file: { exact: all - 1, value: 1 },
        },
      ],
    },
  ]) {
    expect(() =>
      parseSummary(
        JSON.stringify({ ...report, suites: [{ ...first, ...delta }] }),
      ),
    ).toThrow(/summary/i);
  }
  const poi = baseline.find((s) => s.name === "poi")!;
  const exact = { exact: poi.eligible };
  expect(() =>
    replayReport(
      [
        {
          ...first,
          ...poi,
          loads: { loaded: poi.files },
          warnings: 0,
          engine: exact,
          file: exact,
          functions: [
            { ...group, file: exact, engine: exact, eligible: poi.eligible },
          ],
        },
      ],
      build,
      environment,
    ),
  ).toThrow();
});
it("checks control counts and isolates upstream tags which look like addresses", () => {
  const sample = example();
  sample[0].cases[0].functions = ["LOG10", "D4", "_XLPM.AREA"];
  const tags = measure(sample).functions.map((f) => f.name);
  expect(tags).toContain("LOG10");
  expect(tags).toContain("Other tags");
  expect(tags).not.toContain("D4");
  const report = payload();
  for (const delta of [
    { changed: 0 },
    { functions: [{ ...report.suites[0].functions[0], name: "D4" }] },
  ])
    expect(() =>
      parseSummary(
        JSON.stringify({
          ...report,
          suites: [{ ...report.suites[0], ...delta }],
        }),
      ),
    ).toThrow(/summary/i);
});

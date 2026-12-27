import { expect, it } from "vitest";
import {
  aggregate,
  validateAssertions,
  typesOfSource,
  eligible,
  countCases,
  unavailable,
  type Check,
} from "./assertions.js";
import { reference } from "./grid.js";
import {
  parseSourceReport,
  sourceReport,
  summarizePairs,
} from "./source-summary.js";

const history: Check = {
  array: "none",
  source: "cache",
  formula: "same",
  inputs: "same",
  literal: "none",
  history: "exact",
  excel: "exact",
  native: "exact",
  converted: "exact",
  convertedExcel: "exact",
};
function example() {
  const assertions = aggregate([
    ...Array.from({ length: 11 }, (_, i) =>
      unavailable("xls", i === 10 ? 114 : 120),
    ),
    ...Array.from({ length: 2 }, () => ({
      kind: "xlsx" as const,
      extra: 1,
      buckets: countCases(Array(300).fill(history)),
    })),
    unavailable("xlsx", 46, true),
  ]);
  return {
    ...summarizePairs("gnumeric", [
      ...Array(11).fill({
        kind: "xls",
        original: "outside",
        saved: "unsupported",
        noEligible: false,
      }),
      ...Array(3).fill({
        kind: "xlsx",
        original: "corrupt",
        saved: "unsupported",
        noEligible: false,
      }),
    ]),
    assertions,
  };
}
it("balances every eligible case by original format and keeps orphan formulas outside", () => {
  const totals = { xls: 0, xlsx: 0, fods: 0, generated: 0 };
  for (const name of Object.keys(
    reference.suites,
  ) as (keyof typeof reference.suites)[]) {
    let sum = 0;
    for (const kind of typesOfSource(name)) {
      totals[kind] += eligible(name, kind);
      sum += eligible(name, kind);
    }
    expect(sum).toBe(reference.suites[name].eligible);
  }
  expect(totals).toEqual({
    xls: 3290,
    xlsx: 74526,
    fods: 11454,
    generated: 13246,
  });
  const { assertions } = example();
  expect(validateAssertions("gnumeric", assertions)).toBe(true);
  expect(assertions.groups).toMatchObject([
    {
      kind: "xls",
      unavailable: 11,
      completed: 0,
      buckets: [{ source: "xls", n: 1314 }],
    },
    {
      kind: "xlsx",
      completed: 2,
      interrupted: 1,
      extra: 2,
      buckets: [
        { source: "cache", n: 600 },
        { source: "interrupted", n: 46 },
      ],
    },
  ]);
});

it("rejects missing batches, mixed versions, moved counts, leaked fields and impossible verdicts", () => {
  const report = sourceReport([example()], {
    dirty: false,
    revision: "d".repeat(40),
    lockHash: "a".repeat(64),
  });
  const valid = JSON.stringify(report);
  expect(parseSourceReport(valid)).toEqual(report);
  for (const change of [
    { n: 599 },
    { source: "literal" },
    { literal: "exact" },
    { source: "xls" },
    { history: "type" },
    { excel: "value" },
    { formula: "changed" },
    { source: "missing" },
    { path: "private workbook" },
    { convertedExcel: "unsupported" },
  ]) {
    const before = JSON.parse(valid);
    Object.assign(before.suites[0].assertions.groups[1].buckets[0], change);
    expect(() => parseSourceReport(JSON.stringify(before))).toThrow(
      /^Choose a valid Dattam source report/,
    );
  }
  for (const change of [
    { interrupted: 0 },
    { completed: 1 },
    { kind: "xls" },
    { unavailable: 1 },
    { extra: -1 },
  ]) {
    const before = JSON.parse(valid);
    Object.assign(before.suites[0].assertions.groups[1], change);
    expect(() => parseSourceReport(JSON.stringify(before))).toThrow();
  }
  const missing = JSON.parse(valid);
  missing.suites[0].assertions.groups.pop();
  expect(() => parseSourceReport(JSON.stringify(missing))).toThrow();
  const duplicate = JSON.parse(valid);
  const groups = duplicate.suites[0].assertions.groups;
  groups[0].buckets[0].n -= 1;
  groups[1].buckets[0].n += 1;
  expect(() => parseSourceReport(JSON.stringify(duplicate))).toThrow();
  const second = summarizePairs(
    "fast-formula-parser",
    Array(10).fill({
      kind: "generated",
      original: "outside",
      saved: "loaded",
      noEligible: false,
    }),
  );
  expect(() => sourceReport([example(), second], report.build)).toThrow();
});

it.each([
  { formula: "missing" },
  {
    source: "missing",
    excel: "unverified",
    native: "unverified",
    converted: "unverified",
  },
  { history: "unverified", excel: "unverified" },
  { history: "value", excel: "value" },
  { native: "dependency" },
  { history: "type", excel: "type", converted: "value", native: "value" },
  {
    history: "value",
    excel: "value",
    converted: "exact",
    native: "exact",
    convertedExcel: "dependency",
  },
])(
  "requires consistent operands when a shared outcome is exact %j",
  (change) => {
    const sample = example();
    Object.assign(sample.assertions.groups[1].buckets[0], change);
    expect(validateAssertions("gnumeric", sample.assertions)).toBe(false);
  },
);

it.each([
  [1, 2, 645],
  [2, 1, 1],
])(
  "each completed and interrupted file accounts for its eligible cases",
  (completed, interrupted, n) => {
    const sample = example();
    const group = sample.assertions.groups[1];
    group.completed = completed;
    group.interrupted = interrupted;
    group.buckets[0].n = n;
    group.buckets[1].n = 646 - n;
    expect(validateAssertions("gnumeric", sample.assertions)).toBe(false);
  },
);

it("disallows a converted score with two identically absent formulas", () => {
  const sample = example().assertions;
  Object.assign(sample.groups[1].buckets[0], {
    source: "missing",
    formula: "missing",
    history: "unverified",
    excel: "unverified",
    native: "unverified",
    converted: "unverified",
  });
  expect(validateAssertions("gnumeric", sample)).toBe(false);
});

it("requires the same Excel value for both the POI cache and literal comparisons", () => {
  const answer = {
    ...history,
    source: "literal" as const,
    literal: "exact" as const,
    excel: "unverified" as const,
    convertedExcel: "unverified" as const,
  };
  const sample = aggregate([
    ...Array.from({ length: 26 }, () => unavailable("xls", 76)),
    ...Array.from({ length: 3 }, (_, i) => ({
      kind: "xlsx" as const,
      extra: 0,
      buckets: countCases(Array(i === 0 ? 402 : 400).fill(answer)),
    })),
  ]);
  const row = sample.groups[1].buckets[0];
  row.history = "unverified";
  expect(validateAssertions("poi", sample)).toBe(true);
  row.history = "exact";
  expect(validateAssertions("poi", sample)).toBe(false);
});

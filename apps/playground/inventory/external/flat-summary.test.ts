import { expect, it } from "vitest";
import {
  flatReport,
  flatSummary,
  stopped,
  type FlatCase,
} from "./flat-summary.js";
import { aggregate, unavailable } from "./assertions.js";
import {
  parseSourceReport,
  sourceReport,
  summarizePairs,
} from "./source-summary.js";

const original: FlatCase = {
  role: "literal",
  rule: "round",
  digits: 2,
  shape: "scalar",
  literal: "exact",
  excel: "value",
  converted: "value",
  convertedExcel: "exact",
  excelRule: "pass",
  convertedRule: "pass",
};
function full() {
  const flat = flatReport("26.2.7.3", 513, 1, [
    ...Array(11452).fill(original),
    stopped,
    stopped,
  ]);
  return sourceReport(
    [
      {
        ...summarizePairs(
          "libreoffice",
          Array.from({ length: 514 }, (_, i) => ({
            kind: "fods",
            original: "outside",
            saved: "unsupported",
            noEligible: i < 33,
          })),
        ),
        assertions: aggregate(
          Array.from({ length: 514 }, (_, i) =>
            unavailable("fods", i === 0 ? 168 : 22),
          ),
        ),
        flat,
      },
    ],
    { revision: "f".repeat(40), lockHash: "c".repeat(64), dirty: false },
  );
}
it("validates a separate Calc comparison version without changing previous file and XLSX reports", () => {
  const sample = full();
  const round = () => parseSourceReport(JSON.stringify(sample));
  expect(round()).toEqual(sample);
  const result = sample.suites[0].flat!;
  expect(result.buckets).toEqual([
    { ...original, n: 11452 },
    { ...stopped, n: 2 },
  ]);
  expect(result.formula).toBe("undetermined");
  delete sample.suites[0].flat;
  expect(round()).toEqual(sample);
  delete sample.suites[0].assertions;
  expect(round()).toEqual(sample);
});

it("rejects crossed evidence, missing files, unverified answers and leaked paths", () => {
  const sample = full().suites[0].flat!;
  for (const patch of [
    { version: 1 },
    { calc: "private" },
    { completed: 514 },
    { interrupted: 2 },
    { formula: "identical" },
  ])
    expect(flatSummary.safeParse({ ...sample, ...patch }).success).toBe(false);
  for (const patch of [
    { n: 11453 },
    { digits: 16 },
    { digits: 0 },
    { literal: "value" },
    { role: "helper" },
    { rule: "iserror" },
    { converted: "unsupported" },
    { convertedExcel: "type" },
    { convertedExcel: "error" },
    { converted: "type", convertedRule: "type", convertedExcel: "value" },
    { shape: "missing" },
    { formula: "x" },
    { path: "private" },
    { native: "exact" },
    { convertedRule: "fail" },
  ])
    expect(
      flatSummary.safeParse({
        ...sample,
        buckets: [{ ...sample.buckets[0], ...patch }, sample.buckets[1]],
      }).success,
    ).toBe(false);
  const report = full();
  delete report.suites[0].assertions;
  expect(() => parseSourceReport(JSON.stringify(report))).toThrow();
});

it("enforces compatible input types on both comparison rules and error predicates", () => {
  const sample = full().suites[0].flat!;
  function valid(patch: Partial<FlatCase>) {
    return flatSummary.safeParse({
      ...sample,
      buckets: [{ ...sample.buckets[0], ...patch }, sample.buckets[1]],
    }).success;
  }
  for (const outcome of ["type", "error"] as const) {
    expect(valid({ excel: outcome, converted: outcome })).toBe(false);
    expect(
      valid({
        literal: outcome,
        excel: "unverified",
        converted: "unverified",
        convertedExcel: "unverified",
        excelRule: "unknown",
        convertedRule: "unknown",
      }),
    ).toBe(outcome === "type");
  }
  const pred: Partial<FlatCase> = {
    role: "predicate",
    rule: "iserror",
    literal: "none",
    digits: 0,
    excel: "unverified",
    converted: "unverified",
  };
  expect(valid({ ...pred, convertedExcel: "type" })).toBe(false);
  expect(valid({ ...pred, convertedExcel: "error" })).toBe(true);
  expect(valid({ ...pred, convertedExcel: "type", excelRule: "fail" })).toBe(
    true,
  );
  for (const result of ["fail", "name"] as const) {
    expect(
      valid({
        ...pred,
        convertedExcel: "error",
        excelRule: result,
        convertedRule: result,
      }),
    ).toBe(false);
    expect(
      valid({
        ...pred,
        convertedExcel: "exact",
        excelRule: result,
        convertedRule: result,
      }),
    ).toBe(true);
  }
});

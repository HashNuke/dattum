import { expect, it } from "vitest";
import { inspectFlat } from "./flat-rows.js";
import { applyCalc, probes } from "./flat-run.js";
import type { Expectation } from "./flat-comparison.js";
import type { Projection } from "./scoring.js";

const rows = [1, 2, 3, 4, 5].map((i) => ({
  sheet: "First",
  ref: "A" + i,
  excelValue: i === 1 ? 9 : 3,
  functions: [],
  id: "case" + i,
}));
const equal: Expectation = { role: "literal", rule: "equal", value: 3 };
const answers: Expectation[] = [
  equal,
  equal,
  equal,
  equal,
  { role: "predicate", rule: "iserror" },
];
const view: Projection = {
  dateSystem: 1900,
  sheets: [
    {
      name: "First",
      arrays: ["A2:A2", "B3:B3"],
      followers: [],
      cells: [
        ["A1", { formula: "1+2", cached: 9 }],
        ["B1", 3],
        ["A2", { formula: "1+2", cached: 3 }],
        ["B2", 3],
        ["A3", { formula: "1+2", cached: 3 }],
        ["B3", 3],
        ["B4", 3],
        ["A5", { formula: "A5", cached: 3 }],
      ],
    },
  ],
};
it("pairs row and expected column on the same sheet without trusting formula caches or array cells", () => {
  const plans = inspectFlat(view, rows, answers);
  expect(plans.map((p) => [p.row.shape, p.row.literal])).toEqual([
    ["scalar", "exact"],
    ["array", "exact"],
    ["scalar", "unverified"],
    ["missing", "exact"],
    ["scalar", "none"],
  ]);
  expect(plans[4].row).toMatchObject({
    convertedRule: "unknown",
    convertedExcel: "dependency",
    excelRule: "fail",
  });
  expect(probes(plans)).toEqual([
    { left: 9, right: 3, rule: "equal", digits: null },
    { left: 3, right: 3, rule: "equal", digits: null },
  ]);
  expect(() => inspectFlat(view, rows, answers.slice(1))).toThrow();
  expect(() => inspectFlat(view, rows, answers.concat(equal))).toThrow();
});
it("requires a complete ordered sequence of fresh Calc answers and leaves the private plans untouched", () => {
  const plans = inspectFlat(view, rows, answers);
  for (const values of [
    [],
    [true],
    [true, false, true],
    [true, "false"],
    [0, true],
    null,
  ]) {
    expect(() =>
      applyCalc(plans, JSON.stringify({ version: "26.2.7.3", values })),
    ).toThrow();
  }
  const result = applyCalc(
    plans,
    JSON.stringify({ version: "26.2.7.3", values: [false, true] }),
  );
  expect(result.rows[0]).toMatchObject({
    excel: "value",
    converted: "exact",
    excelRule: "fail",
    convertedRule: "pass",
    convertedExcel: "value",
  });
  expect(result.rows.slice(1)).toEqual(plans.slice(1).map((p) => p.row));
  expect(result.version).toBe("26.2.7.3");
  expect(JSON.stringify(result)).not.toContain("right");
  expect(plans[0].row.excelRule).toBe("unknown");
});

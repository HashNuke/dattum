import { it, expect } from "vitest";
import {
  stopped,
  type FlatSummary,
} from "../../inventory/external/flat-summary";
import { flatView } from "./flat-view";

const literal = {
  ...stopped,
  role: "literal",
  rule: "equal",
  shape: "scalar",
  literal: "exact",
  excel: "exact",
  converted: "value",
  convertedExcel: "value",
  excelRule: "pass",
  convertedRule: "fail",
  n: 7,
} as const;
const predicate = {
  ...stopped,
  role: "predicate",
  rule: "iserror",
  shape: "scalar",
  excelRule: "name",
  convertedRule: "pass",
  convertedExcel: "error",
  n: 3,
} as const;
const report: FlatSummary = {
  version: 2,
  calc: "26.2.7.3",
  completed: 5,
  interrupted: 1,
  formula: "undetermined",
  buckets: [
    literal,
    {
      ...literal,
      rule: "round",
      digits: 2,
      converted: "tolerance",
      convertedExcel: "tolerance",
      convertedRule: "pass",
      n: 2,
    },
    {
      ...literal,
      excel: "value",
      excelRule: "fail",
      converted: "exact",
      convertedRule: "pass",
      n: 8,
    },
    { ...literal, excel: "value", excelRule: "fail", n: 6 },
    predicate,
    {
      ...stopped,
      role: "literal",
      shape: "scalar",
      literal: "type",
      rule: "equal",
      n: 4,
    },
    { ...stopped, n: 1 },
    { ...stopped, role: "matrix", shape: "array", n: 10 },
  ],
};
it("uses separate denominators for typed literals, predicates and unavailable cases", () => {
  const view = flatView(report, "convertedRule");
  expect(view).toMatchObject({
    total: 41,
    literals: 27,
    preserved: 23,
    predicates: 3,
    other: 10,
    interrupted: 1,
  });
  expect(view.typed).toEqual([
    { key: "excel", exact: 9, close: 0, different: 14, unknown: 4 },
    { key: "converted", exact: 8, close: 2, different: 13, unknown: 4 },
    { key: "convertedExcel", exact: 0, close: 2, different: 21, unknown: 4 },
  ]);
  expect(view.roles).toMatchObject({ matrix: 10, interrupted: 1 });
  expect(view.rules).toEqual([
    { rule: "equal", pass: 8, fail: 13, unknown: 4 },
    { rule: "round", pass: 2, fail: 0, unknown: 0 },
    { rule: "iserror", pass: 3, fail: 0, unknown: 0 },
  ]);
});
it("withholds joint verdicts when either side is unverified and separates the disagreement directions", () => {
  const excel = flatView(report, "excelRule"),
    copy = flatView(report, "convertedRule");
  expect(excel.rules[0]).toEqual({
    rule: "equal",
    pass: 7,
    fail: 14,
    unknown: 4,
  });
  expect(excel.rules[2]).toEqual({
    rule: "iserror",
    pass: 0,
    fail: 0,
    unknown: 3,
  });
  expect(excel.joint).toEqual(copy.joint);
  expect(excel.joint).toEqual([
    { rule: "equal", both: 0, excel: 7, converted: 8, neither: 6, unknown: 4 },
    { rule: "round", both: 2, excel: 0, converted: 0, neither: 0, unknown: 0 },
    {
      rule: "iserror",
      both: 0,
      excel: 0,
      converted: 0,
      neither: 0,
      unknown: 3,
    },
  ]);
});

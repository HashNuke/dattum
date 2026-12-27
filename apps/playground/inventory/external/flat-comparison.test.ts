import { expect, it } from "vitest";
import type { StoredValue } from "@dattam/core";
import { flatObservation, type Expectation } from "./flat-comparison.js";
import type { Reading } from "./scoring.js";

const expected: Expectation = {
  role: "literal",
  rule: "round",
  digits: 2,
  value: 2.401,
};
const actual: Reading = { state: "value", value: 2.399 };
function result(
  answer = expected,
  b: StoredValue | undefined = 2.401,
  calculated = actual,
  cache: StoredValue = { formula: "2.4", cached: 2.4 },
  excel: string | number = 2.4,
) {
  return flatObservation(answer, {
    b,
    reading: calculated,
    cell: cache,
    excel,
    array: false,
  });
}

it("uses the original operand and separates numeric checks from literal survival and typed agreement", () => {
  const before = result();
  expect(before.row).toMatchObject({
    role: "literal",
    rule: "round",
    digits: 2,
    literal: "exact",
    excel: "value",
    converted: "value",
    convertedExcel: "value",
  });
  expect(before.excel).toEqual({
    rule: "round",
    digits: 2,
    left: 2.4,
    right: 2.401,
  });
  expect(before.converted).toEqual({
    rule: "round",
    digits: 2,
    left: 2.399,
    right: 2.401,
  });
  for (const changed of [
    result({ ...expected, value: 2.399 }),
    result(expected, 2.4),
    result(expected, { formula: "2.401", cached: 2.401 }),
  ]) {
    expect(changed.excel).toBeUndefined();
    expect(changed.converted).toBeUndefined();
    expect(changed.row).toMatchObject({
      excel: "unverified",
      converted: "unverified",
      excelRule: "unknown",
      convertedRule: "unknown",
    });
  }
  expect(result({ ...expected, value: "2.401" }, "2.401").row).toMatchObject({
    excelRule: "type",
    convertedRule: "type",
    excel: "type",
  });
  expect(result(expected, 2.401, actual, 7).row).toMatchObject({
    shape: "missing",
    excelRule: "unknown",
    convertedRule: "unknown",
  });
});

it("checks ISERROR as a predicate only, without using column B or crediting diagnostic errors", () => {
  for (const [value, status] of [
    [{ error: "#N/A" }, "pass"],
    [{ error: "#DIV/0!" }, "pass"],
    ["#N/A", "fail"],
    [3, "fail"],
    [{ error: "#NAME?" }, "name"],
  ] as const) {
    const check = result(
      { role: "predicate", rule: "iserror" },
      true,
      { state: "value", value },
      { formula: "E1", cached: value },
      typeof value === "object" ? value.error : value,
    );
    expect(check.row).toMatchObject({
      excelRule: status,
      convertedRule: status,
      excel: "unverified",
      converted: "unverified",
      literal: "none",
    });
    expect(check.excel).toBeUndefined();
  }
  for (const reason of [
    "dependency",
    "missing",
    "limit",
    "unsupported",
    "syntax",
  ] as const) {
    expect(
      result({ role: "predicate", rule: "iserror" }, false, {
        state: "unverified",
        reason,
      }).row.convertedRule,
    ).toBe("unknown");
  }
});

it("rejects unknown shapes and keeps case-insensitive equality distinct from typed comparison", () => {
  const answer: Expectation = { role: "literal", rule: "equal", value: "Yes" };
  expect(
    result(
      answer,
      "Yes",
      { state: "value", value: "yes" },
      { formula: "D1", cached: "yes" },
      "yes",
    ),
  ).toMatchObject({
    row: { excel: "value" },
    excel: { left: "yes", right: "Yes", rule: "equal", digits: null },
  });
  expect(
    result(answer, "Yes", actual, { formula: "D1", cached: "wrong" }, "yes").row
      .excelRule,
  ).toBe("unknown");
  expect(
    flatObservation(expected, {
      b: 2.401,
      reading: actual,
      cell: { formula: "D1", cached: 2.4 },
      excel: 2.4,
      array: true,
    }).row,
  ).toMatchObject({
    shape: "array",
    excel: "unverified",
    convertedRule: "unknown",
  });
  expect(result({ role: "matrix" }).row).toMatchObject({
    shape: "array",
    excel: "unverified",
    convertedRule: "unknown",
  });
});

it("withholds credit for internal calculation diagnostics in all comparisons", () => {
  for (const [error, reason] of [
    ["#CYCLE!", "dependency"],
    ["#LIMIT!", "limit"],
  ]) {
    const reading: Reading = { state: "value", value: { error } };
    expect(
      result({ role: "predicate", rule: "iserror" }, true, reading).row,
    ).toMatchObject({
      convertedRule: "unknown",
      convertedExcel: reason,
    });
    expect(result(expected, 2.401, reading).row).toMatchObject({
      convertedRule: "unknown",
      converted: reason,
      convertedExcel: reason,
    });
  }
});

it("keeps typed text observations even if one side cannot be sent through XML 1.0", () => {
  const value = "a\u{1F600}";
  for (const text of [
    "x\ud83d",
    "\ude00",
    "\u0001",
    "\ufffe",
    "x".repeat(32768),
  ]) {
    const plan = result(
      { role: "literal", rule: "equal", value },
      value,
      { state: "value", value: text },
      { formula: "D1", cached: value },
      value,
    );
    expect(plan.converted).toBeUndefined();
    expect(plan.row).toMatchObject({
      converted: "value",
      convertedRule: "type",
      excel: "exact",
    });
    expect(plan.excel?.left).toBe(value);
  }
});

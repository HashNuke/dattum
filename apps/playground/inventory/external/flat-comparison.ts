import type { Scalar, StoredValue } from "@dattum/core";
import type { Reading } from "./scoring.js";
import type { Scenario } from "./grid.js";
import { difference, grade, recorded } from "./source-comparisons.js";
import { stopped, type FlatCase } from "./flat-summary.js";

export type Expectation =
  | {
      role: "literal";
      rule: "equal" | "round" | "significant";
      value: string | number | boolean;
      digits?: number;
    }
  | { role: "predicate"; rule: "iserror" }
  | {
      role: Exclude<FlatCase["role"], "literal" | "predicate" | "interrupted">;
    };

export type Probe = {
  left: string | number;
  right: string | number;
  rule: "equal" | "round" | "significant";
  digits: number | null;
};
export type ComparisonPlan = {
  row: FlatCase;
  excel?: Probe;
  converted?: Probe;
};

const formula = (cell?: StoredValue) =>
  typeof cell === "object" && "formula" in cell;
/** Only observed values can satisfy ISERROR. A NAME error can itself be
 * caused by missing function support. It is not positive predicate evidence. */
function predicate(v: Scalar): FlatCase["excelRule"] {
  if (typeof v !== "object") return "fail";
  return v.error === "#NAME?" ? "name" : "pass";
}

// These are evaluator diagnostics. They cannot establish spreadsheet behavior.
function observed(reading: Reading): Reading {
  if (reading.state === "value" && typeof reading.value === "object") {
    if (reading.value.error === "#CYCLE!")
      return { state: "unverified", reason: "dependency" };
    if (reading.value.error === "#LIMIT!")
      return { state: "unverified", reason: "limit" };
  }
  return reading;
}

// Formula text functions can return an isolated UTF-16 surrogate. Such a
// result is observable in JS, but even a character reference is invalid XML.
function probeText(value: string) {
  if (!value || value.length > 32767) return false;
  for (const c of value) {
    const n = c.codePointAt(0)!;
    if (
      (n < 32 && n !== 9 && n !== 10 && n !== 13) ||
      (n >= 0xd800 && n <= 0xdfff) ||
      n === 0xfffe ||
      n === 0xffff
    )
      return false;
  }
  return true;
}

/** Prepare typed checks separately from the fresh Calc comparisons.
 * The copy's B value only gates survival. The original operand is always
 * used to run a literal check. No spreadsheet expression is exported. */
export function flatObservation(
  answer: Expectation,
  copy: {
    cell?: StoredValue;
    b?: StoredValue;
    reading: Reading;
    excel: Scenario["excelValue"];
    array: boolean;
  },
): ComparisonPlan {
  const shape =
    answer.role === "matrix" || copy.array
      ? "array"
      : formula(copy.cell)
        ? "scalar"
        : "missing";
  const row: FlatCase = {
    ...stopped,
    role: answer.role,
    shape,
    rule: "rule" in answer ? answer.rule : "none",
    digits: answer.role === "literal" ? (answer.digits ?? 0) : 0,
  };
  const plan: ComparisonPlan = { row };
  if (answer.role !== "literal" && answer.role !== "predicate") return plan;
  if (answer.role === "literal") {
    row.literal = difference(
      typeof copy.b === "object" && "formula" in copy.b ? undefined : copy.b,
      answer.value,
    );
    if (row.literal !== "exact") return plan;
  }
  if (shape !== "scalar") return plan;
  const excel = recorded(copy.cell, copy.excel);
  const reading = observed(copy.reading);
  const actual = reading.state === "value" ? reading.value : undefined;
  row.convertedExcel = grade(reading, excel);
  if (answer.role === "predicate") {
    if (excel !== undefined) row.excelRule = predicate(excel);
    if (actual !== undefined) row.convertedRule = predicate(actual);
    return plan;
  }
  row.excel = difference(excel, answer.value);
  row.converted = grade(reading, answer.value);
  for (const side of ["excel", "converted"] as const) {
    const value = side === "excel" ? excel : actual;
    if (value === undefined) continue;
    const expected = answer.value;
    const valid =
      (typeof value === "number" && typeof expected === "number") ||
      (answer.rule === "equal" &&
        typeof value === "string" &&
        typeof expected === "string" &&
        probeText(value) &&
        probeText(expected));
    if (valid) {
      plan[side] = {
        rule: answer.rule,
        digits: answer.digits ?? null,
        left: value,
        right: expected,
      };
    } else row[side === "excel" ? "excelRule" : "convertedRule"] = "type";
  }
  return plan;
}

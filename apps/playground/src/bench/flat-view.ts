import type {
  FlatCase,
  FlatSummary,
} from "../../inventory/external/flat-summary";

export const ruleLabels = {
  equal: "Equality",
  round: "ROUND",
  significant: "ROUNDSIG",
  iserror: "ISERROR",
} as const;
export const dispositions = {
  value: "Other data type",
  date: "Date",
  time: "Time",
  currency: "Currency",
  missing: "Missing expected value",
  settings: "Other calculation settings",
  language: "Other formula language",
  coordinate: "Coordinate absent",
  constant: "Formula constant",
  computed: "Calculated expectation",
  covered: "Covered cell",
  helper: "Other comparison",
  "no-check": "No check formula",
  matrix: "Matrix",
  repeated: "Repeated expression",
  interrupted: "Interrupted",
} satisfies Record<Exclude<FlatCase["role"], "literal" | "predicate">, string>;
type Bucket = FlatSummary["buckets"][number];
const sum = (rows: Bucket[], match: (b: Bucket) => boolean = () => true) =>
  rows.reduce((n, b) => n + (match(b) ? b.n : 0), 0);
const decided = (v: FlatCase["excelRule"]) => v === "pass" || v === "fail";
export type Side = "excelRule" | "convertedRule";

/** The same eligible case can be a typed match and fail a source assertion.
 * Keep both denominators, both outcomes and every abstention visible. */
export function flatView({ buckets }: FlatSummary, side: Side) {
  const total = sum(buckets),
    values = buckets.filter((b) => b.role === "literal");
  const literals = sum(values),
    preserved = sum(values, (b) => b.literal === "exact");
  const predicates = sum(buckets, (b) => b.role === "predicate");
  const typed = (["excel", "converted", "convertedExcel"] as const).map(
    (key) => {
      const exact = sum(values, (b) => b[key] === "exact");
      const close = sum(values, (b) => b[key] === "tolerance");
      const different = sum(values, (b) =>
        ["type", "value", "error"].includes(b[key]),
      );
      return {
        key,
        exact,
        close,
        different,
        unknown: literals - exact - close - different,
      };
    },
  );
  const roles: Partial<Record<keyof typeof dispositions, number>> = {};
  for (const { role, n } of buckets) {
    if (role !== "literal" && role !== "predicate")
      roles[role] = (roles[role] ?? 0) + n;
  }
  const groups = (Object.keys(ruleLabels) as (keyof typeof ruleLabels)[])
    .map((rule) => ({ rule, rows: buckets.filter((b) => b.rule === rule) }))
    .filter((g) => g.rows.length);
  const rules = groups.map(({ rule, rows }) => ({
    rule,
    pass: sum(rows, (b) => b[side] === "pass"),
    fail: sum(rows, (b) => b[side] === "fail"),
    unknown: sum(rows, (b) => !decided(b[side])),
  }));
  const joint = groups.map(({ rule, rows }) => ({
    rule,
    both: sum(
      rows,
      (b) => b.excelRule === "pass" && b.convertedRule === "pass",
    ),
    excel: sum(
      rows,
      (b) => b.excelRule === "pass" && b.convertedRule === "fail",
    ),
    converted: sum(
      rows,
      (b) => b.excelRule === "fail" && b.convertedRule === "pass",
    ),
    neither: sum(
      rows,
      (b) => b.excelRule === "fail" && b.convertedRule === "fail",
    ),
    unknown: sum(
      rows,
      (b) => !decided(b.excelRule) || !decided(b.convertedRule),
    ),
  }));
  const reasons = {
    "Changed or unverified expected value": literals - preserved,
    "No scalar formula in copy": sum(
      buckets,
      (b) =>
        (b.literal === "exact" || b.role === "predicate") &&
        b.shape !== "scalar",
    ),
    "Operand outside comparison scope": sum(buckets, (b) => b[side] === "type"),
    "Unverified NAME error": sum(buckets, (b) => b[side] === "name"),
    "Other unavailable answer": sum(
      buckets,
      (b) =>
        b[side] === "unknown" &&
        (b.literal === "exact" || b.role === "predicate") &&
        b.shape === "scalar",
    ),
  };
  return {
    total,
    literals,
    preserved,
    predicates,
    other: total - literals - predicates - (roles.interrupted ?? 0),
    interrupted: roles.interrupted ?? 0,
    typed,
    roles,
    rules,
    joint,
    reasons,
  };
}

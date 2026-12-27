import { z } from "zod";
import reference from "./reference.json" with { type: "json" };
const roles = z.enum([
  "literal",
  "predicate",
  "value",
  "date",
  "time",
  "currency",
  "missing",
  "settings",
  "language",
  "coordinate",
  "constant",
  "computed",
  "covered",
  "helper",
  "no-check",
  "matrix",
  "repeated",
  "interrupted",
]);
const verdict = z.enum([
  "exact",
  "value",
  "type",
  "error",
  "tolerance",
  "unverified",
]);
const calculation = z.enum([
  ...verdict.options,
  "unsupported",
  "dependency",
  "limit",
  "syntax",
  "missing",
  "formula",
  "inputs",
  "array",
]);
const outcome = z.enum(["pass", "fail", "type", "unknown", "name"]);
const shape = z.strictObject({
  role: roles,
  rule: z.enum(["equal", "round", "significant", "iserror", "none"]),
  digits: z.int().min(0).max(15),
  shape: z.enum(["scalar", "array", "missing", "interrupted"]),
  literal: z.enum([...verdict.options, "none"]),
  excel: verdict,
  converted: calculation,
  convertedExcel: calculation,
  excelRule: outcome,
  convertedRule: outcome,
});
export type FlatCase = z.infer<typeof shape>;
export const stopped: FlatCase = {
  role: "interrupted",
  rule: "none",
  digits: 0,
  shape: "interrupted",
  literal: "none",
  excel: "unverified",
  converted: "unverified",
  convertedExcel: "unverified",
  excelRule: "unknown",
  convertedRule: "unknown",
};

const identity = (b: FlatCase) =>
  Object.keys(shape.shape)
    .map((k) => b[k as keyof FlatCase])
    .join("/");
const verified = (v: string) =>
  ["exact", "type", "value", "error", "tolerance"].includes(v);

function valid(b: FlatCase) {
  const {
    rule,
    digits,
    role,
    literal,
    shape: status,
    excel,
    converted,
    convertedExcel,
    excelRule,
    convertedRule,
  } = b;
  if (role === "interrupted" || status === "interrupted")
    return identity(b) === identity(stopped);
  if (
    literal === "error" ||
    (role === "matrix" && status !== "array") ||
    (rule === "round" || rule === "significant") !== digits > 0
  )
    return false;
  if (
    (role === "literal") !== (literal !== "none") ||
    (role === "predicate") !== (rule === "iserror")
  )
    return false;
  if ((rule === "none") !== (role !== "literal" && role !== "predicate"))
    return false;
  const ready =
    status === "scalar" && (literal === "exact" || role === "predicate");
  const unknown = excelRule === "unknown" && convertedRule === "unknown";
  const noScore = excel === "unverified" && converted === "unverified";
  if (!ready) return unknown && noScore && convertedExcel === "unverified";
  if (convertedExcel === "array" || converted === "array") return false;
  if (role === "predicate") {
    if (!noScore || excelRule === "type" || convertedRule === "type")
      return false;
    if ((excelRule === "unknown") !== (convertedExcel === "unverified"))
      return false;
    if (
      excelRule !== "unknown" &&
      (convertedRule === "unknown") === verified(convertedExcel)
    )
      return false;
    if (verified(convertedExcel)) {
      // Only two typed errors can differ by error code. A text error
      // spelling and an actual error must always differ by type.
      const errors =
        Number(excelRule !== "fail") + Number(convertedRule !== "fail");
      if (errors === 1 && convertedExcel !== "type") return false;
      if (errors === 0 && convertedExcel === "error") return false;
      if (errors === 2) {
        if (convertedExcel !== "exact" && convertedExcel !== "error")
          return false;
        if (
          convertedExcel === "error" &&
          excelRule === "name" &&
          convertedRule === "name"
        )
          return false;
      }
    }
  } else {
    for (const [result, check] of [
      [excel, excelRule],
      [converted, convertedRule],
    ] as const) {
      if (result === "error" || (result === "type" && check !== "type"))
        return false;
    }
    if (excelRule === "name" || convertedRule === "name") return false;
    if (
      (excel === "unverified") !== (excelRule === "unknown") ||
      (excel === "unverified") !== (convertedExcel === "unverified")
    )
      return false;
    if (
      converted === "unverified" ||
      verified(converted) === (convertedRule === "unknown")
    )
      return false;
    if (verified(convertedExcel)) {
      // The literal is never an error. When both results have its type
      // their mutual comparison can differ only by value.
      const mismatches =
        Number(excel === "type") + Number(converted === "type");
      if (
        mismatches === 0 &&
        (convertedExcel === "type" || convertedExcel === "error")
      )
        return false;
      if (mismatches === 1 && convertedExcel !== "type") return false;
    }
    if (excel === "exact" && converted !== convertedExcel) return false;
    if (converted === "exact" && convertedExcel !== excel) return false;
    if (convertedExcel === "exact" && converted !== excel) return false;
    if (
      excel !== "unverified" &&
      (!verified(converted) || !verified(convertedExcel)) &&
      converted !== convertedExcel
    )
      return false;
    if (
      (excel === "exact" && excelRule === "fail") ||
      (converted === "exact" && convertedRule === "fail")
    )
      return false;
  }
  return convertedExcel !== "exact" || excelRule === convertedRule;
}

const bucket = shape.extend({ n: z.int().positive() });
type Bucket = z.infer<typeof bucket>;
const pin = reference.suites.libreoffice;
/** The Flat OpenDocument check is a separate, versioned comparison on
 * converted input. It cannot grant an original XLSX observation or ODS load. */
export const flatSummary = z
  .strictObject({
    version: z.literal(2),
    calc: z.string().regex(/^\d{1,3}\.\d{1,3}\.\d{1,3}(?:\.\d{1,3})?$/),
    formula: z.literal("undetermined"),
    completed: z.int().positive(),
    interrupted: z.int().nonnegative(),
    buckets: z.array(bucket).min(1).max(pin.eligible),
  })
  .refine((data) => {
    if (data.completed + data.interrupted !== pin.files) return false;
    let cases = 0,
      lost = 0;
    const seen = new Set<string>();
    for (const b of data.buckets) {
      if (!valid(b) || seen.has(identity(b))) return false;
      seen.add(identity(b));
      cases += b.n;
      if (b.role === "interrupted") lost += b.n;
    }
    const empty =
      Math.max(0, data.interrupted - lost) +
      Math.max(0, data.completed - (cases - lost));
    return (
      cases === pin.eligible &&
      (!lost || data.interrupted > 0) &&
      empty <= pin.withoutEligible
    );
  });
export type FlatSummary = z.infer<typeof flatSummary>;
export function flatReport(
  calc: string,
  completed: number,
  interrupted: number,
  cases: FlatCase[],
): FlatSummary {
  const entries = new Map<string, Bucket>();
  for (const c of cases) {
    const key = identity(c),
      bucket = entries.get(key) ?? { ...c, n: 0 };
    bucket.n++;
    entries.set(key, bucket);
  }
  return flatSummary.parse({
    version: 2,
    calc,
    completed,
    interrupted,
    formula: "undetermined",
    buckets: [...entries.values()],
  });
}

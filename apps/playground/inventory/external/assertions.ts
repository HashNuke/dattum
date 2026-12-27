import { z } from "zod";
import type { Suite } from "./grid.js";
import { origins } from "./origins.js";
import reference from "./reference.json" with { type: "json" };

/** Eligible GRID cases by the original file format, frozen at the source
 * revision. POI and Gnumeric each have two distinct file populations. */
export const kinds = z.enum(["xlsx", "xls", "fods", "generated"]);
export type Kind = z.infer<typeof kinds>;
function files(name: Suite, kind: Kind) {
  const origin = origins[name];
  if ("generated" in origin)
    return kind === "generated" ? reference.suites[name].files : 0;
  return kind === "generated" ? 0 : origin[kind];
}
export const typesOfSource = (name: Suite) =>
  kinds.options.filter((kind) => files(name, kind) > 0);
export function eligible(name: Suite, kind: Kind) {
  if (!files(name, kind)) return 0;
  const legacy = name === "gnumeric" ? 1314 : name === "poi" ? 1976 : 0;
  return kind === "xls" ? legacy : reference.suites[name].eligible - legacy;
}

const decision = z.enum([
  "exact",
  "tolerance",
  "value",
  "type",
  "error",
  "unverified",
  "array",
]);
const engine = z.enum([
  ...decision.options,
  "unsupported",
  "dependency",
  "limit",
  "syntax",
  "missing",
  "formula",
  "inputs",
]);
const observed = z.strictObject({
  array: z.enum(["none", "single", "multi"]),
  source: z.enum([
    "cache",
    "literal",
    "layout",
    "computed",
    "missing",
    "generated",
    "xls",
    "fods",
    "interrupted",
  ]),
  formula: z.enum(["same", "changed", "missing", "unknown"]),
  inputs: z.enum(["same", "changed", "uncertain", "unknown"]),
  literal: z.enum([
    "exact",
    "tolerance",
    "value",
    "type",
    "error",
    "unverified",
    "none",
  ]),
  history: decision,
  excel: decision,
  native: engine,
  converted: engine,
  convertedExcel: engine,
});
export type Check = z.infer<typeof observed>;
const positive = z.int().positive(),
  count = z.int().nonnegative();
const bucket = observed.extend({ n: positive });
type Bucket = z.infer<typeof bucket>;
const group = z.strictObject({
  kind: kinds,
  completed: count,
  unavailable: count,
  interrupted: count,
  extra: count,
  buckets: z.array(bucket),
});
export const assertions = z.strictObject({
  version: z.literal(1),
  groups: z.array(group).min(1).max(4),
});
type Assertions = z.infer<typeof assertions>;
export type FileChecks = {
  kind: Kind;
  extra: number;
  buckets: Bucket[];
  status?: "unavailable" | "interrupted";
};
const key = (b: Check) =>
  Object.keys(observed.shape)
    .map((k) => b[k as keyof Check])
    .join("/");

/** Summarize only fixed outcome categories before leaving the worker. */
function combine(rows: (Check | Bucket)[]) {
  const merged = new Map<string, Bucket>();
  for (const row of rows) {
    const k = key(row);
    const target = merged.get(k) ?? { ...row, n: 0 };
    target.n += "n" in row ? row.n : 1;
    merged.set(k, target);
  }
  return [...merged.values()];
}
export const countCases = (items: Check[]) => combine(items);

export function unavailable(
  kind: Kind,
  n: number,
  stopped = false,
): FileChecks {
  const source = stopped ? "interrupted" : kind;
  if (source === "xlsx") throw Error("Missing XLSX measurement");
  return {
    kind,
    extra: 0,
    status: stopped ? "interrupted" : "unavailable",
    buckets: n
      ? [
          {
            n,
            source,
            array: "none",
            formula: "unknown",
            inputs: "unknown",
            literal: "none",
            history: "unverified",
            excel: "unverified",
            native: "unverified",
            converted: "unverified",
            convertedExcel: "unverified",
          },
        ]
      : [],
  };
}

/** Group equal outcomes without losing the joint distribution. A near match
 * with a historic cache cannot turn into an exact match with an authored test. */
export function aggregate(inputs: FileChecks[]): Assertions {
  const groups = [...new Set(inputs.map((f) => f.kind))].map((kind) => {
    const selected = inputs.filter((f) => f.kind === kind);
    return {
      kind,
      completed: selected.filter((f) => !f.status).length,
      interrupted: selected.filter((f) => f.status === "interrupted").length,
      unavailable: selected.filter((f) => f.status === "unavailable").length,
      extra: selected.reduce((n, f) => n + f.extra, 0),
      buckets: combine(selected.flatMap((f) => f.buckets)),
    };
  });
  return { version: 1, groups };
}

function consistent(name: Suite, kind: Kind, b: Check) {
  const {
    source,
    inputs,
    formula,
    literal,
    history,
    excel,
    native,
    converted,
    convertedExcel,
  } = b;
  const outcomes = [history, excel, native, converted, convertedExcel];
  if (source === "interrupted" || kind !== "xlsx") {
    return (
      source === (kind === "xlsx" ? "interrupted" : kind) &&
      inputs === "unknown" &&
      formula === "unknown" &&
      b.array === "none" &&
      literal === "none" &&
      outcomes.every((v) => v === "unverified")
    );
  }
  if (
    inputs === "unknown" ||
    formula === "unknown" ||
    (inputs === "same" && formula === "changed")
  )
    return false;
  const scalar = b.array === "none";
  if (
    [native, converted, convertedExcel].some((v) => (v === "array") === scalar)
  )
    return false;
  if ([history, excel].some((v) => (v === "array") !== (b.array === "multi")))
    return false;
  if (source === "cache") {
    if (name === "poi" || literal !== "none" || history !== excel) return false;
  } else if (source === "literal") {
    if (
      name !== "poi" ||
      literal === "none" ||
      (scalar && literal !== "exact" && converted !== "unverified")
    )
      return false;
  } else {
    if (
      source !== "missing" &&
      !(name === "poi" && (source === "layout" || source === "computed"))
    )
      return false;
    if (
      literal !== "none" ||
      (b.array !== "multi" && excel !== "unverified") ||
      (name !== "poi" && history !== excel) ||
      (scalar && (native !== "unverified" || converted !== "unverified"))
    )
      return false;
  }
  // The three comparisons share operands. If one edge is exact the
  // other two compare the same values. A missing Excel answer cannot
  // simultaneously support agreement with a calculation.
  const known = source === "cache" || source === "literal";
  if (
    formula === "missing" &&
    b.array !== "multi" &&
    (history !== "unverified" || excel !== "unverified")
  )
    return false;
  if (inputs === "same" && literal !== "none" && literal !== "exact")
    return false;
  if (b.array !== "multi" && history !== "unverified") {
    if (known && excel === "unverified") return false;
    if (scalar && convertedExcel === "unverified") return false;
  }
  if (formula === "missing") {
    // With a known original owner, only the saved formula can be absent.
    // Equivalent projected inputs imply both owners are absent.
    if (known && inputs === "same") return false;
    if (
      scalar &&
      (known || inputs === "same") &&
      convertedExcel !== "unverified"
    )
      return false;
  }
  if (!scalar || !known) return true;
  if (
    native === "unverified" ||
    (excel === "unverified") !== (convertedExcel === "unverified")
  )
    return false;
  if (
    formula === "missing" &&
    converted !== "missing" &&
    converted !== "unverified"
  )
    return false;
  if (literal !== "none" && literal !== "exact") return true;
  if (converted === "unverified" || (inputs === "same" && native !== converted))
    return false;
  if (excel === "exact" && converted !== convertedExcel) return false;
  if (converted === "exact" && convertedExcel !== excel) return false;
  if (convertedExcel === "exact" && converted !== excel) return false;
  if (
    excel !== "unverified" &&
    (!decision.safeParse(converted).success ||
      !decision.safeParse(convertedExcel).success) &&
    converted !== convertedExcel
  )
    return false;
  return true;
}

/** The reference denominator includes unavailable formats and every
 * interrupted case. A partial selection is checked against its own pins. */
export function validateAssertions(name: Suite, data: Assertions) {
  const types = typesOfSource(name);
  if (types.length !== data.groups.length) return false;
  return types.every((kind) => {
    const g = data.groups.find((item) => item.kind === kind);
    if (!g || g.completed + g.interrupted + g.unavailable !== files(name, kind))
      return false;
    if (
      kind === "xlsx"
        ? g.unavailable !== 0 || g.completed === 0
        : g.unavailable !== files(name, kind) || g.extra !== 0
    )
      return false;
    if (g.buckets.reduce((n, b) => n + b.n, 0) !== eligible(name, kind))
      return false;
    if (new Set(g.buckets.map(key)).size !== g.buckets.length) return false;
    const lost = g.buckets.reduce(
      (n, b) => n + (b.source === "interrupted" ? b.n : 0),
      0,
    );
    if (
      (!g.interrupted && lost) ||
      (!g.completed && kind === "xlsx" && lost !== eligible(name, kind))
    )
      return false;
    // The pinned suites mixing BIFF and XLSX have no zero-case files.
    // Other suites have one file kind, so this allowance is shared.
    const empty =
      Math.max(0, g.interrupted - lost) +
      Math.max(0, g.completed - (eligible(name, kind) - lost));
    if (empty > reference.suites[name].withoutEligible) return false;
    return g.buckets.every((b) => consistent(name, kind, b));
  });
}

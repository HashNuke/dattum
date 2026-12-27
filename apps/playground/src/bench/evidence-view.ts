import type { SourceReport } from "../../inventory/external/source-summary";
import type { Check } from "../../inventory/external/assertions";

export const routes = {
  excel: "Excel vs source",
  native: "Dattam on original vs source",
  converted: "Dattam on copy vs source",
  convertedExcel: "Dattam on copy vs Excel",
  history: "Original cache vs Excel",
} as const;
export type Route = keyof typeof routes;
export const observations = {
  exact: "Exact value and type",
  tolerance: "Within tolerance",
  type: "Different type",
  value: "Different value",
  error: "Different error",
  unsupported: "Unsupported formula",
  syntax: "Syntax error",
  dependency: "Unverified dependency",
  limit: "Evaluation limit",
  missing: "Missing formula",
  inputs: "Different inputs",
  formula: "Different expression",
  unverified: "No verified answer",
  interrupted: "Interrupted cases",
  array: "Array comparison unavailable",
} satisfies Record<Check[Route] | "interrupted", string>;
type Group = NonNullable<
  SourceReport["suites"][number]["assertions"]
>["groups"][number];

function count(group: Group, field: keyof Check, value: string) {
  return group.buckets.reduce((n, b) => n + (b[field] === value ? b.n : 0), 0);
}

/** Show individual sources. A match with a historical cache has a different
 * interpretation from a match with an explicit expected cell. */
export function evidenceView(suites: SourceReport["suites"], route: Route) {
  let eligible = 0,
    available = 0,
    extra = 0,
    interrupted = 0;
  const counts: Partial<Record<Check[Route] | "interrupted", number>> = {};
  const rows = suites.flatMap(({ name, assertions }) =>
    (assertions?.groups ?? []).flatMap((group) => {
      const n = group.buckets.reduce((sum, b) => sum + b.n, 0);
      eligible += n;
      if (group.unavailable) return [];
      interrupted += group.interrupted;
      extra += group.extra;
      available += n;
      for (const bucket of group.buckets) {
        const value =
          bucket.source === "interrupted" ? "interrupted" : bucket[route];
        counts[value] = (counts[value] ?? 0) + bucket.n;
      }
      const disputed = group.buckets.filter(
        (b) =>
          b.source === "literal" &&
          ["type", "value", "error"].includes(b.excel),
      );
      function compareDisputed(side: "native" | "converted") {
        const result = { agree: 0, differ: 0, unscored: 0 };
        for (const row of disputed) {
          const grade = row[side];
          if (grade === "exact" || grade === "tolerance") result.agree += row.n;
          else if (["type", "value", "error"].includes(grade))
            result.differ += row.n;
          else result.unscored += row.n;
        }
        return result;
      }
      const exact = count(group, route, "exact"),
        close = count(group, route, "tolerance");
      const different =
        count(group, route, "error") +
        count(group, route, "type") +
        count(group, route, "value");
      return [
        {
          name,
          n,
          exact,
          close,
          different,
          unscored: n - exact - close - different,
          literal: count(group, "source", "literal"),
          preserved: count(group, "literal", "exact"),
          cache: count(group, "source", "cache"),
          single: count(group, "array", "single"),
          multi: count(group, "array", "multi"),
          differences: disputed.reduce((sum, b) => sum + b.n, 0),
          nativeDisagreement: compareDisputed("native"),
          copyDisagreement: compareDisputed("converted"),
          uncertain: count(group, "inputs", "uncertain"),
          unknown: count(group, "inputs", "unknown"),
          unknownFormula: count(group, "formula", "unknown"),
          missingFormula: count(group, "formula", "missing"),
          interrupted: count(group, "source", "interrupted"),
          same: count(group, "inputs", "same"),
          changed: count(group, "inputs", "changed"),
          sameFormula: count(group, "formula", "same"),
          changedFormula: count(group, "formula", "changed"),
        },
      ];
    }),
  );
  return { counts, eligible, available, extra, interrupted, rows };
}

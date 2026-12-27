import { flatSummary } from "./flat-summary.js";
import { z } from "zod";
import type { Suite } from "./grid.js";
import { origins } from "./origins.js";
import reference from "./reference.json" with { type: "json" };
import { buildSchema, loadingSchema, metadata } from "./summary.js";

import { assertions, kinds, validateAssertions } from "./assertions.js";
const result = z.enum([
  ...loadingSchema.options,
  "warnings",
  "restricted",
  "restricted-warnings",
]);
const group = z.strictObject({
  kind: kinds,
  original: z.union([result, z.literal("outside")]),
  saved: result,
  files: z.int().positive(),
});
type Group = z.infer<typeof group>;
type Pair = Omit<Group, "files"> & { noEligible: boolean };
const key = ({ kind, original, saved }: Omit<Group, "files">) =>
  [kind, original, saved].join("/");
const suite = z
  .strictObject({
    name: z.enum(Object.keys(reference.suites) as [Suite, ...Suite[]]),
    upstream: z.string().regex(/^[0-9a-f]{40}$/),
    noEligible: z.int().nonnegative(),
    pairs: z.array(group).min(1),
    assertions: assertions.optional(),
    flat: flatSummary.optional(),
  })
  .refine(({ name, upstream, noEligible, pairs, assertions, flat }) => {
    if (flat && (!assertions || name !== "libreoffice")) return false;
    if (assertions && !validateAssertions(name, assertions)) return false;
    const pin = reference.suites[name];
    if (upstream !== pin.upstream || noEligible !== pin.withoutEligible)
      return false;
    const policy = origins[name];
    // Match replayLoads. A reader that never started provides no evidence.
    if (pairs.every((p) => p.saved === "terminated")) return false;
    const native = pairs.filter((p) => p.kind === "xlsx");
    if (native.length && native.every((p) => p.original === "terminated"))
      return false;
    if (new Set(pairs.map(key)).size !== pairs.length) return false;
    const counts = { xlsx: 0, xls: 0, fods: 0, generated: 0 };
    for (const p of pairs) {
      if ((p.original === "outside") !== (p.kind !== "xlsx")) return false;
      counts[p.kind] += p.files;
    }
    return (
      kinds.options.every((kind) => {
        const expected =
          "generated" in policy
            ? kind === "generated"
              ? pin.files
              : 0
            : kind === "generated"
              ? 0
              : policy[kind];
        return counts[kind] === expected;
      }) && Object.values(counts).reduce((a, b) => a + b, 0) === pin.files
    );
  });
const header = {
  ...metadata,
  scenario: "external.sources",
  mode: "sources",
} as const;
const schema = z.strictObject({
  scenario: z.literal(header.scenario),
  version: z.literal(header.version),
  mode: z.literal(header.mode),
  license: z.literal(header.license),
  source: z.literal(header.source),
  grid: z.literal(header.grid),
  oracle: z.literal(header.oracle),
  build: buildSchema,
  suites: z
    .array(suite)
    .min(1)
    .max(8)
    .refine(
      (rows) =>
        new Set(rows.map((r) => r.name)).size === rows.length &&
        rows.every((r) => !!r.assertions === !!rows[0].assertions),
    ),
});
export type SourceReport = z.infer<typeof schema>;

/** A warning and a read-only restriction can coexist on the same workbook.
 * Count the file once and retain both flags for the two-way breakdown. */
export function classify(outcome: {
  status: z.infer<typeof loadingSchema>;
  warnings?: boolean;
  blocked?: boolean;
}): Group["saved"] {
  if (outcome.status !== "loaded") return outcome.status;
  if (outcome.blocked)
    return outcome.warnings ? "restricted-warnings" : "restricted";
  return outcome.warnings ? "warnings" : "loaded";
}

/** Keep original and Excel-resaved outcomes paired. Separate marginal totals
 * would hide a conversion fixing one workbook while breaking another. */
export function summarizePairs(name: Suite, observations: Pair[]) {
  const groups = new Map<string, Group>();
  let noEligible = 0;
  for (const p of observations) {
    const { kind, original, saved } = p;
    const bucket = key(p);
    const item = groups.get(bucket) ?? { kind, original, saved, files: 0 };
    item.files++;
    groups.set(bucket, item);
    if (p.noEligible) noEligible++;
  }
  return {
    name,
    upstream: reference.suites[name].upstream,
    noEligible,
    pairs: [...groups.values()],
  };
}

/** This report has a file denominator independent of the formula score. */
export function sourceReport(
  suites: SourceReport["suites"],
  build: SourceReport["build"],
) {
  return schema.parse({ ...header, suites, build });
}

/** Untrusted reports may only contain fixed categories, pins and counts. */
export function parseSourceReport(text: string): SourceReport {
  try {
    return schema.parse(JSON.parse(text));
  } catch {
    throw Error("Choose a valid Dattum source report.");
  }
}

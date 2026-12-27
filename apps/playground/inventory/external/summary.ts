import { z } from "zod";
import reference from "./reference.json" with { type: "json" };
import policies from "./exclusions.json" with { type: "json" };
import type { Suite } from "./grid.js";

/** Only reference counts and reasons are shipped. This is the denominator,
 * with zero claims about Dattam's formula results or file acceptance. */
export const baseline = (Object.keys(reference.suites) as Suite[]).map(
  (name) => {
    const { files, rows, eligible, withoutCases } = reference.suites[name];
    return {
      name,
      files,
      rows,
      eligible,
      withoutCases,
      spills: policies[name].spills,
      skips: { ...policies[name].skips },
    };
  },
);

const integer = z.int().nonnegative();
const counts = z
  .strictObject({
    name: z.enum(Object.keys(reference.suites) as [Suite, ...Suite[]]),
    files: integer,
    rows: integer,
    eligible: integer,
    withoutCases: integer,
    spills: integer,
    skips: z.record(z.string(), integer),
  })
  .refine((value) => {
    const source = reference.suites[value.name];
    const policy = policies[value.name];
    return (
      value.files === source.files &&
      value.rows === source.rows &&
      value.eligible === source.eligible &&
      value.withoutCases === source.withoutCases &&
      value.spills === policy.spills &&
      Object.keys(policy.skips).length === Object.keys(value.skips).length &&
      Object.entries(policy.skips).every(
        ([reason, n]) => value.skips[reason] === n,
      )
    );
  });
export type Counts = z.infer<typeof counts>;
const buildSchema = z
  .strictObject({
    revision: z
      .string()
      .regex(/^[0-9a-f]{40}$/)
      .nullable(),
    lockHash: z.string().regex(/^[0-9a-f]{64}$/),
    dirty: z.boolean().nullable(),
  })
  .refine((value) => (value.revision === null) === (value.dirty === null));
const credit =
  "Derived input counts from GRID Spreadsheet Benchmark v1, CC BY 4.0. Upstream fixtures retain their own licenses.";
const metadata = {
  scenario: "external.formulas",
  version: 1,
  grid: reference.revision,
  oracle: reference.oracle,
  license: credit,
  source:
    "https://github.com/GRID-is/spreadsheet-benchmark/tree/" +
    reference.revision,
} as const;
const summary = z.strictObject({
  scenario: z.literal(metadata.scenario),
  version: z.literal(metadata.version),
  grid: z.literal(metadata.grid),
  oracle: z.literal(metadata.oracle),
  license: z.literal(credit),
  source: z.literal(metadata.source),
  mode: z.literal("inventory"),
  build: buildSchema,
  suites: z
    .array(counts)
    .min(1)
    .max(8)
    .refine((rows) => new Set(rows.map((r) => r.name)).size === rows.length),
});

/** Validate a developer report before writing even a partial result. */
export function inventoryReport(
  suites: Counts[],
  build: z.infer<typeof buildSchema>,
) {
  return summary.parse({ ...metadata, mode: "inventory", suites, build });
}
export type Summary = z.infer<typeof summary>;

/** Never echo a user-supplied path, workbook cell, or invalid report field. */
export function parseSummary(text: string): Summary {
  try {
    return summary.parse(JSON.parse(text));
  } catch {
    throw Error(
      "Choose a valid Dattam compatibility summary for the current GRID reference.",
    );
  }
}

export function totals(suites: Counts[]) {
  return suites.reduce(
    (all, s) => ({
      files: all.files + s.files,
      withoutCases: all.withoutCases + s.withoutCases,
      rows: all.rows + s.rows,
      eligible: all.eligible + s.eligible,
      excluded: all.excluded + s.rows - s.eligible,
      spills: all.spills + s.spills,
    }),
    { files: 0, withoutCases: 0, rows: 0, eligible: 0, excluded: 0, spills: 0 },
  );
}

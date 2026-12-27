import { z } from "zod";
import reference from "./reference.json" with { type: "json" };
import policies from "./exclusions.json" with { type: "json" };
import type { Suite } from "./grid.js";

/** Only reference counts and reasons are shipped. This is the denominator,
 * with zero claims about Dattum's formula results or file acceptance. */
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
export const buildSchema = z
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
export const metadata = {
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
export const verdictSchema = z.enum([
  "load",
  "interrupted",
  "unsupported",
  "syntax",
  "limit",
  "reference",
  "spill",
  "array",
  "formula",
  "inputs",
  "missing",
  "dependency",
  "value",
  "type",
  "error",
  "exact",
  "tolerance",
]);
const outcomes = z.partialRecord(verdictSchema, z.int().positive());
export const loadingSchema = z.enum([
  "loaded",
  "unsupported",
  "corrupt",
  "conflict",
  "protected",
  "limit",
  "terminated",
  "timeout",
]);
const loadCounts = z.partialRecord(loadingSchema, z.int().positive());
const group = z.strictObject({
  name: z.union([
    z.literal("No function"),
    z.literal("Lambda parameters"),
    z.literal("Other tags"),
    z
      .string()
      .regex(/^[A-Z][A-Z0-9._]{0,40}$/)
      .refine((name) => name === "LOG10" || !/^[A-Z]{1,3}\d+$/.test(name)),
  ]),
  eligible: z.int().positive(),
  file: outcomes,
  engine: outcomes,
});
function total(values: Record<string, number>) {
  return Object.values(values).reduce((a, b) => a + b, 0);
}
/** A successful import with identical inputs has to yield the same
 * calculation result as the independent route. Only reader failures
 * can change a file outcome without changing the engine outcome. */
function consistent({
  eligible,
  file,
  engine,
}: Pick<z.infer<typeof group>, "eligible" | "file" | "engine">) {
  if (
    total(file) !== eligible ||
    total(engine) !== eligible ||
    engine.load ||
    engine.formula ||
    engine.missing ||
    engine.inputs ||
    file.interrupted ||
    (engine.interrupted ?? 0) > (file.load ?? 0)
  )
    return false;
  for (const [key, n] of Object.entries(file)) {
    if (
      !["load", "formula", "missing", "inputs"].includes(key) &&
      n > (engine[key as keyof typeof engine] ?? 0)
    )
      return false;
  }
  return true;
}
const measurement = counts
  .safeExtend({
    loads: loadCounts,
    blocked: integer,
    warnings: integer,
    failedSkips: integer,
    changed: integer,
    file: outcomes,
    engine: outcomes,
    functions: z.array(group).min(1).max(1024),
  })
  .refine((row) => {
    const loaded = row.loads.loaded ?? 0;
    const refused = row.files - loaded;
    const interrupted = (row.loads.timeout ?? 0) + (row.loads.terminated ?? 0);
    const missed = row.file.load ?? 0;
    const skipped = row.rows - row.eligible;
    if (
      total(row.loads) !== row.files ||
      row.warnings > loaded ||
      row.blocked > loaded ||
      row.failedSkips > skipped ||
      (!refused && (row.failedSkips || missed)) ||
      (!loaded && (row.failedSkips !== skipped || missed !== row.eligible)) ||
      refused - row.withoutCases > missed + row.failedSkips ||
      loaded - row.withoutCases > row.rows - missed - row.failedSkips ||
      (!interrupted && row.engine.interrupted) ||
      (interrupted === refused && (row.engine.interrupted ?? 0) !== missed) ||
      interrupted - row.withoutCases >
        (row.engine.interrupted ?? 0) + row.failedSkips ||
      row.spills > (row.engine.spill ?? 0) + (row.engine.interrupted ?? 0) ||
      row.changed < row.eligible - (row.engine.interrupted ?? 0) ||
      (interrupted === row.files && row.changed !== 0) ||
      !consistent(row) ||
      row.functions.some((f) => !consistent(f)) ||
      new Set(row.functions.map((f) => f.name)).size !== row.functions.length
    )
      return false;
    const noFunction = row.functions.find((f) => f.name === "No function");
    for (const track of ["file", "engine"] as const) {
      const sums: Record<string, number> = {};
      for (const f of row.functions) {
        for (const [k, n] of Object.entries(f[track])) {
          const key = k as keyof typeof row.file;
          const isolated =
            f === noFunction ? 0 : (noFunction?.[track][key] ?? 0);
          if (n + isolated > (row[track][key] ?? 0)) return false;
          sums[k] = (sums[k] ?? 0) + n;
        }
      }
      for (const [k, n] of Object.entries(row[track]))
        if ((sums[k] ?? 0) < n) return false;
    }
    return true;
  });
export type Measurement = z.infer<typeof measurement>;
const environmentSchema = z.strictObject({
  node: z.string().regex(/^v\d+\.\d+\.\d+$/),
  platform: z.string().regex(/^[a-z0-9]{2,20}$/),
  arch: z.string().regex(/^[a-z0-9_]{2,20}$/),
  cpus: z.int().positive(),
  memoryMiB: z.int().positive(),
  elapsedMs: integer,
  started: z.iso.datetime(),
});
/** Stable identifier shared with archived reports. Change it only when the scoring rules change. */
export const scoring = "dattam-typed-v1";
const clock = "2026-11-09T00:00:00.000Z UTC en-US";
const replay = summary.extend({
  mode: z.literal("replay"),
  environment: environmentSchema,
  clock: z.literal(clock),
  scoring: z.literal(scoring),
  suites: z
    .array(measurement)
    .min(1)
    .max(8)
    .refine((rows) => new Set(rows.map((s) => s.name)).size === rows.length),
});
const anySummary = z.discriminatedUnion("mode", [summary, replay]);
export type ReplayReport = z.infer<typeof replay>;
/** Reject even internally generated results with an invalid partition.
 * No expression, address or per-case outcome belongs in a browser report. */
export function replayReport(
  suites: Measurement[],
  build: z.infer<typeof buildSchema>,
  environment: z.infer<typeof environmentSchema>,
) {
  return replay.parse({
    ...metadata,
    mode: "replay",
    build,
    suites,
    scoring,
    clock,
    environment,
  });
}
export type Summary = z.infer<typeof anySummary>;

/** Never echo a user-supplied path, workbook cell, or invalid report field. */
export function parseSummary(text: string): Summary {
  try {
    return anySummary.parse(JSON.parse(text));
  } catch {
    throw Error(
      "Choose a valid Dattum compatibility summary for the current GRID reference.",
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

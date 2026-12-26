import { z } from "zod";
import {
  environment,
  reportsSchema,
  summary,
  type Environment,
} from "./runner.ts";
import { cases } from "./scenarios.ts";

export const limit = 2 * 1024 * 1024;
/** Independent upper bound including the worksheet overscan in both axes. */
export function cellBound(width: number, height: number) {
  return (Math.ceil(width / 150) + 5) * (Math.ceil(height / 36) + 7);
}
export const metrics = [
  "mount",
  "jump",
  "dispatch",
  "publication",
  "mutation",
  "editFrame",
  "scroll",
  "return",
] as const;
export type Metric = (typeof metrics)[number];
export const viewSchema = z.object({
  scenario: z.literal("view.scroll"),
  version: z.literal(1),
  fixture: z.literal("stock-wide-v1"),
  inputDigest: z.string().min(1),
  seed: z.int(),
  rows: z.union([z.literal(50000), z.literal(100000)]),
  columns: z.literal(52),
  inspector: z.boolean(),
  preset: z.enum(["smoke", "standard"]),
  source: z.enum(["development", "production", "automation"]),
  environment,
  status: z.enum(["passed", "cancelled", "failed"]),
  error: z.string().optional(),
  mounted: z.int().nonnegative(),
  gridWidth: z.int().nonnegative(),
  gridHeight: z.int().nonnegative(),
  bound: z.int().nonnegative(),
  inspectorNodes: z.int().nonnegative(),
  peakMemoryBytes: z.number().nonnegative().nullable(),
  digest: z.string(),
  timings: z.partialRecord(
    z.enum(metrics),
    z.array(z.number().nonnegative()).max(30),
  ),
});
export type ViewReport = z.infer<typeof viewSchema>;
type Entry = {
  key: string;
  config: Record<string, unknown>;
  env: Environment;
  values: number[];
  digest: string | null;
  failure?: string;
};
function normalize(input: unknown): Entry[] {
  if (Array.isArray(input))
    return reportsSchema.parse(input).flatMap((report) => {
      const { options, environment: env } = report;
      const expected = cases(options.mode).filter(
        (c) => options.scenario === "all" || options.scenario === c.name,
      );
      if (!expected.length) throw Error("Empty core scenario");
      if (
        report.cases.some(
          (c) =>
            !expected.some(
              (e) => e.name === c.name && e.listeners === c.listeners,
            ),
        )
      )
        throw Error("Unexpected core case");
      return expected.map((spec) => {
        const found = report.cases.filter(
          (c) => c.name === spec.name && c.listeners === spec.listeners,
        );
        const c = found[0];
        if (found.length > 1) throw Error("Duplicate case " + spec.name);
        const key = [spec.mode, spec.name, spec.listeners].join("/");
        const valid =
          c &&
          c.mode === spec.mode &&
          c.status === "passed" &&
          c.digest &&
          report.inputDigest &&
          c.durationsMs.length === options.samples &&
          c.notifications === spec.operations * spec.listeners &&
          c.operations === spec.operations;
        return {
          key,
          config: {
            ...options,
            fixtureVersion: report.fixtureVersion,
            scenarioVersion: report.scenarioVersion,
            columns: report.columns,
            inputDigest: report.inputDigest,
            extensions: report.extensions,
          },
          env,
          values: c?.durationsMs ?? [],
          digest: c?.digest ?? null,
          failure: !c
            ? "missing"
            : !valid
              ? c.reason || "invalid sample"
              : undefined,
        };
      });
    });
  const family = (input as { scenario?: string } | null)?.scenario;
  if (family !== "view.scroll")
    throw Error("Unsupported report family " + (family ?? "unknown"));
  const r = viewSchema.parse(input);
  if (r.environment.target !== "browser" || !r.environment.viewport)
    throw Error("Missing browser viewport");
  const {
    scenario,
    version,
    fixture,
    inputDigest,
    seed,
    rows,
    columns,
    inspector,
    preset,
    source,
  } = r;
  return metrics.map((key) => {
    const values = r.timings[key] ?? [];
    const count = key === "mount" || preset === "smoke" ? 1 : 30;
    const valid =
      r.status === "passed" &&
      r.digest &&
      values.length === count &&
      r.mounted > 0 &&
      r.gridWidth > 0 &&
      r.gridHeight > 0 &&
      r.bound === cellBound(r.gridWidth, r.gridHeight) &&
      r.mounted <= r.bound &&
      !!r.inspectorNodes === inspector;
    return {
      key: scenario + "/" + key,
      config: {
        version,
        fixture,
        inputDigest,
        seed,
        rows,
        columns,
        inspector,
        preset,
        source,
        gridWidth: r.gridWidth,
        gridHeight: r.gridHeight,
      },
      env: r.environment,
      values,
      digest: r.digest,
      failure:
        r.status !== "passed"
          ? r.error || r.status
          : !r.timings[key]
            ? "missing"
            : !valid
              ? r.error || "invalid sample"
              : undefined,
    };
  });
}
function entries(data: unknown) {
  const list = normalize(data);
  const map = new Map(list.map((e) => [e.key, e]));
  if (map.size !== list.length) throw Error("Duplicate scenario identity");
  return map;
}

/** Compare raw samples only when both inputs describe the same workload. */
export function compareReports(baseline: unknown, candidate: unknown) {
  const a = entries(baseline),
    b = entries(candidate);
  const issues = new Set<string>(),
    errors = new Set<string>(),
    warnings = new Set<string>();
  const rows = [];
  for (const key of new Set([...a.keys(), ...b.keys()])) {
    const left = a.get(key),
      right = b.get(key);
    if (
      !left ||
      !right ||
      left.failure === "missing" ||
      right.failure === "missing"
    )
      issues.add("Missing " + key);
    if (!left || !right) continue;
    for (const field of Object.keys(left.config)) {
      if (
        JSON.stringify(left.config[field]) !==
        JSON.stringify(right.config[field])
      )
        issues.add(field);
    }
    for (const field of [
      "runtime",
      "os",
      "locale",
      "target",
      "viewport",
    ] as const) {
      if (JSON.stringify(left.env[field]) !== JSON.stringify(right.env[field]))
        issues.add(field);
    }
    for (const field of ["cpu", "memoryBytes", "lockHash"] as const) {
      if (left.env[field] === null || left.env[field] !== right.env[field])
        warnings.add(field + " missing or different");
    }
    if (left.env.dirty || right.env.dirty) warnings.add("Uncommitted changes");
    if (left.failure || right.failure || left.digest !== right.digest)
      errors.add(
        key + " · " + (left.failure || right.failure || "digest mismatch"),
      );
    const before = summary(left.values),
      after = summary(right.values);
    const deltaMs = (after.medianMs ?? 0) - (before.medianMs ?? 0);
    rows.push({
      key,
      before,
      after,
      baselineSamples: left.values.length,
      candidateSamples: right.values.length,
      deltaMs,
      percent: before.medianMs ? (deltaMs / before.medianMs) * 100 : null,
    });
  }
  const status = issues.size
    ? "incompatible"
    : errors.size
      ? "incorrect"
      : "comparable";
  return {
    status,
    issues: [...issues, ...errors],
    warnings: [...warnings],
    rows: status === "comparable" ? rows : [],
  };
}

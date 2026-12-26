import { z } from "zod";
import { cases, check, fixture, names, prepare } from "./scenarios";

const mode = z.enum(["spreadsheet", "table"]);
const count = z.int().positive();
const timing = z.number().nonnegative();
const optionsSchema = z
  .object({
    mode,
    scenario: z.enum([...names, "all"]),
    rows: count.min(101).max(100000),
    seed: z.int().min(0).max(0xffffffff),
    samples: count.max(1000),
    warmups: z.int().min(0).max(100),
    timeoutMs: count.default(120000),
  })
  .refine(
    (o) => o.mode === "table" || o.scenario !== "table.sort",
    "Sort needs table mode",
  );
export const environment = z.object({
  runtime: z.string(),
  target: z.enum(["browser", "node"]),
  os: z.string(),
  locale: z.string(),
  cpu: z.string().nullable(),
  memoryBytes: timing.nullable(),
  revision: z.string().nullable(),
  dirty: z.boolean().nullable(),
  lockHash: z.string().nullable(),
  viewport: z
    .object({ width: count, height: count, scale: z.number().positive() })
    .nullable(),
});
const resultSchema = z.object({
  mode,
  name: z.enum(names),
  listeners: z.int().nonnegative(),
  operations: count,
  status: z.enum(["passed", "failed", "cancelled", "timeout", "skipped"]),
  reason: z.string().nullable(),
  durationsMs: z.array(timing),
  medianMs: timing.nullable(),
  p95Ms: timing.nullable(),
  digest: z.string().nullable(),
  heapDeltaBytes: z.number().nullable(),
  notifications: z.number().nullable(),
});
/** Wire contract shared by the playground, CLI and future comparison tools. */
export const reportSchema = z.object({
  version: z.literal(1),
  fixtureVersion: z.literal(1),
  scenarioVersion: z.literal(1),
  options: optionsSchema,
  environment,
  inputDigest: z.string().nullable(),
  columns: z.literal(8),
  extensions: z.array(z.string()),
  cases: z.array(resultSchema),
});
export const reportsSchema = z.array(reportSchema).min(1);
export type Options = z.input<typeof optionsSchema>;
export type Environment = z.infer<typeof environment>;
export type Report = z.infer<typeof reportSchema>;
type Result = z.infer<typeof resultSchema>;

/** Use nearest rank for p95. Small samples intentionally omit it. */
export function summary(durations: number[]) {
  const sorted = durations.slice().sort((a, b) => a - b);
  const n = sorted.length;
  return {
    medianMs: n
      ? (sorted[Math.floor((n - 1) / 2)] + sorted[Math.floor(n / 2)]) / 2
      : null,
    p95Ms: n >= 30 ? sorted[Math.ceil(n * 0.95) - 1] : null,
  };
}
type Hooks = {
  signal?: AbortSignal;
  progress?: (done: number, total: number) => void;
  yieldControl?: () => Promise<void>;
};

/** Each operation batch is synchronous. Cancellation takes effect between samples. */
export async function run(
  config: Options,
  env: Environment,
  hooks: Hooks = {},
): Promise<Report> {
  const options = optionsSchema.parse(config);
  const { rows, seed, mode, scenario, samples, warmups, timeoutMs } = options;
  const specs = cases(mode).filter(
    (item) => scenario === "all" || item.name === scenario,
  );
  const skipped = env.target === "browser" && rows > 200;
  const input = skipped ? null : fixture(rows, seed);
  const results: Result[] = [];
  let done = 0;
  for (const spec of specs) {
    const durationsMs: number[] = [];
    const result: Result = {
      ...spec,
      durationsMs,
      status: "passed",
      reason: null,
      digest: null,
      heapDeltaBytes: null,
      notifications: null,
      ...summary([]),
    };
    const deadline = performance.now() + timeoutMs;
    if (!input) {
      result.status = "skipped";
      result.reason =
        "Use the CLI for more than 200 rows to avoid blocking browser input.";
    } else {
      try {
        for (let i = 0; i < samples + warmups; i++) {
          if (hooks.signal?.aborted) {
            result.status = "cancelled";
            result.reason = "Cancelled between samples";
            break;
          }
          if (performance.now() >= deadline) {
            result.status = "timeout";
            result.reason = "Case exceeded " + timeoutMs + " ms";
            break;
          }
          const sample = prepare(input, spec);
          try {
            const start = performance.now();
            const observed = sample.execute();
            const duration = performance.now() - start;
            if (i >= warmups) durationsMs.push(duration);
            const digest = check(input, spec, observed);
            if (result.digest !== null && result.digest !== digest)
              throw Error("Inconsistent digest");
            result.digest = digest;
            result.notifications = observed.notifications;
          } finally {
            sample.dispose();
          }
          hooks.progress?.(++done, specs.length * (samples + warmups));
          if (performance.now() > deadline) {
            result.status = "timeout";
            result.reason = "Case exceeded " + timeoutMs + " ms";
            break;
          }
          if (hooks.yieldControl) await hooks.yieldControl();
        }
      } catch (error) {
        result.status = "failed";
        result.reason = String(error instanceof Error ? error.message : error);
      }
    }
    results.push({ ...result, ...summary(durationsMs) });
    if (result.status === "cancelled") break;
  }
  return reportSchema.parse({
    version: 1,
    fixtureVersion: 1,
    scenarioVersion: 1,
    options,
    environment: env,
    columns: 8,
    extensions: [],
    inputDigest: input?.digest ?? null,
    cases: results,
  });
}

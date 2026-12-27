import type { Scenario } from "./grid.js";
import type { Observation } from "./replay.js";

export type Batch = {
  source: { digest: string };
  cases: Scenario[];
  result: Observation;
};
export type Track = "file" | "engine";
export type Verdict = Observation[Track][number];
export type Histogram = Partial<Record<Verdict, number>>;
export type Breakdown = {
  eligible: number;
  file: Histogram;
  engine: Histogram;
};
export type FunctionCounts = Breakdown & { name: string };
function increment<K extends string>(
  target: Partial<Record<K, number>>,
  key: K,
  n = 1,
) {
  target[key] = (target[key] ?? 0) + n;
}
export function mergeCounts<K extends string>(
  rows: Partial<Record<K, number>>[],
) {
  const result: Partial<Record<K, number>> = {};
  for (const row of rows)
    for (const key of Object.keys(row) as K[])
      increment(result, key, row[key]!);
  return result;
}

/** A formula counts once per distinct function it mentions. These buckets
 * overlap, so they cannot be summed to obtain the suite denominator. */
export function measure(batch: Batch[]) {
  const functions = new Map<string, FunctionCounts>();
  const file: Histogram = {},
    engine: Histogram = {};
  const loads: Partial<Record<Observation["load"]["status"], number>> = {};
  let changed = 0,
    blocked = 0,
    warnings = 0,
    failedSkips = 0;
  for (const { source, cases, result } of batch) {
    const active = cases.filter((c) => !c.skip);
    const loaded = result.load.status === "loaded";
    const interrupted = ["terminated", "timeout"].includes(result.load.status);
    if (
      result.digest !== source.digest ||
      active.length !== result.file.length ||
      active.length !== result.engine.length ||
      result.file.some((f) => (f === "load") === loaded) ||
      result.engine.some((e) => (e === "interrupted") !== interrupted)
    )
      throw Error("Measurement disagrees with source manifest");
    changed += result.changed;
    increment(loads, result.load.status);
    if (result.load.status === "loaded") {
      if (result.load.warnings) warnings++;
      if (result.load.blocked) blocked++;
    } else failedSkips += cases.length - active.length;
    for (const [i, c] of active.entries()) {
      const f = result.file[i],
        e = result.engine[i];
      increment(file, f);
      increment(engine, e);
      const names = c.functions.length
        ? c.functions.map((name) =>
            name.startsWith("_XLPM.")
              ? "Lambda parameters"
              : name !== "LOG10" && /^[A-Z]{1,3}\d+$/.test(name)
                ? "Other tags"
                : name,
          )
        : ["No function"];
      for (const name of new Set(names)) {
        const counts = functions.get(name) ?? {
          name,
          eligible: 0,
          file: {},
          engine: {},
        };
        counts.eligible++;
        increment(counts.file, f);
        increment(counts.engine, e);
        functions.set(name, counts);
      }
    }
  }
  return {
    loads,
    warnings,
    blocked,
    failedSkips,
    changed,
    file,
    engine,
    functions: [...functions.values()].sort((a, b) =>
      a.name < b.name ? -1 : a.name > b.name ? 1 : 0,
    ),
  };
}

/** Keep the fixed eligible count for both routes. The optional second
 * denominator also charges skipped cases from files Dattam could not load. */
export function rates(hist: Histogram, eligible: number, failedSkips = 0) {
  const exact = hist.exact ?? 0;
  const close = exact + (hist.tolerance ?? 0);
  const charged = eligible + failedSkips;
  return {
    exact,
    close,
    strictRate: eligible ? exact / eligible : 0,
    closeRate: eligible ? close / eligible : 0,
    charged,
    chargedRate: charged ? close / charged : 0,
  };
}

/** The pooled rate weights cases equally. The mean weights suites equally. */
export function distribution(
  rows: (Breakdown & { failedSkips?: number })[],
  track: Track,
) {
  const hist = mergeCounts(rows.map((s) => s[track]));
  const eligible = rows.reduce((n, s) => n + s.eligible, 0);
  const extra =
    track === "file" ? rows.reduce((n, s) => n + (s.failedSkips ?? 0), 0) : 0;
  const mean =
    rows.reduce((n, s) => n + rates(s[track], s.eligible).strictRate, 0) /
    (rows.length || 1);
  return { hist, eligible, mean, ...rates(hist, eligible, extra) };
}

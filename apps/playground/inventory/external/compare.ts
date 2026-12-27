import { createHash } from "node:crypto";
import { realpathSync, writeFileSync } from "node:fs";
import { dirname, relative, isAbsolute, sep } from "node:path";
import { fileURLToPath } from "node:url";
import { z } from "zod";
import type { Batch } from "./measure.js";
import { reference, type Suite } from "./grid.js";
import {
  buildSchema,
  loadingSchema,
  metadata,
  scoring,
  verdictSchema,
} from "./summary.js";

const key = z.string().regex(/^[a-f0-9]{64}$/);
const group = z
  .strictObject({
    name: z.enum(Object.keys(reference.suites) as [Suite, ...Suite[]]),
    workbooks: z.array(z.tuple([key, loadingSchema, z.int().nonnegative()])),
    cases: z.array(z.tuple([key, verdictSchema, verdictSchema])),
  })
  .refine(({ workbooks, cases }) => {
    let i = 0;
    for (const [, status, n] of workbooks) {
      if (n > cases.length - i) return false;
      const loaded = status === "loaded";
      const interrupted = status === "timeout" || status === "terminated";
      for (let j = 0; j < n; j++) {
        const [, file, engine] = cases[i++];
        if (
          (file !== "load") !== loaded ||
          (engine === "interrupted") !== interrupted ||
          file === "interrupted" ||
          engine === "load" ||
          engine === "missing" ||
          engine === "formula" ||
          engine === "inputs" ||
          (loaded &&
            file !== engine &&
            file !== "missing" &&
            file !== "formula" &&
            file !== "inputs")
        )
          return false;
      }
    }
    return i === cases.length;
  });
const schema = z.strictObject({
  version: z.literal(1),
  mode: z.literal("cases"),
  grid: z.literal(reference.revision),
  scoring: z.literal(scoring),
  license: z.literal(metadata.license),
  source: z.literal(metadata.source),
  build: buildSchema,
  suites: z
    .array(group)
    .min(1)
    .max(8)
    .refine((rows) => new Set(rows.map((s) => s.name)).size === rows.length),
});
type RecordFile = z.infer<typeof schema>;
function hash(...values: unknown[]) {
  return createHash("sha256").update(JSON.stringify(values)).digest("hex");
}

/** Make opaque join keys for a fixed GRID release. Include files with no
 * scored rows and bind every case to its exact workbook and coordinates. */
export function caseSet(name: Suite, books: Batch[]) {
  const set: z.infer<typeof group> = { name, workbooks: [], cases: [] };
  for (const [i, { source, cases, result }] of books.entries()) {
    const id = hash(name, i, source.digest);
    let j = 0;
    for (const c of cases) {
      if (c.skip) continue;
      set.cases.push([
        hash(id, c.id, c.sheet, c.ref),
        result.file[j],
        result.engine[j],
      ]);
      j++;
    }
    set.workbooks.push([id, result.load.status, j]);
    if (
      source.digest !== result.digest ||
      j !== result.file.length ||
      j !== result.engine.length
    )
      throw Error("Case count or input changed");
  }
  return set;
}

export function record(
  build: RecordFile["build"],
  suites: RecordFile["suites"],
) {
  return schema.parse({
    version: 1,
    mode: "cases",
    grid: metadata.grid,
    scoring,
    build,
    suites,
    license: metadata.license,
    source: metadata.source,
  });
}

/** Case observations are private and separate from the public aggregate.
 * Refuse to overwrite an existing report or save inside the checkout. */
export function save(path: string, current: RecordFile) {
  const root = realpathSync(
    fileURLToPath(new URL("../../../../", import.meta.url)),
  );
  const dir = relative(root, realpathSync(dirname(path)));
  if (dir !== ".." && !dir.startsWith(".." + sep) && !isAbsolute(dir))
    throw Error("Choose a case file outside the source tree");
  writeFileSync(path, JSON.stringify(current), { flag: "wx", mode: 0o600 });
}
const rank = (value: string) =>
  value === "exact" || value === "loaded" ? 2 : value === "tolerance" ? 1 : 0;

/** Reject stale identities. Ordered matches make a simultaneous regression
 * and improvement visible even when the suite's overall total is unchanged. */
export function comparison(raw: string, current: RecordFile) {
  const error = new Error(
    "Choose a matching case file with the same suites, inputs, scoring method and reference",
  );
  let previous: RecordFile;
  try {
    previous = schema.parse(JSON.parse(raw));
  } catch {
    throw error;
  }
  if (previous.suites.length !== current.suites.length) throw error;
  const report = {
    workbooks: { lost: 0, gained: 0 },
    file: { lost: 0, gained: 0 },
    engine: { lost: 0, gained: 0 },
    examples: [] as { track: string; id: string; from: string; to: string }[],
  };
  function track(
    route: "workbooks" | "file" | "engine",
    id: string,
    from: string,
    to: string,
  ) {
    if (rank(from) > rank(to)) {
      report[route].lost++;
      if (report.examples.length < 12)
        report.examples.push({ track: route, id, from, to });
    }
    if (rank(from) < rank(to)) report[route].gained++;
  }
  for (const suite of current.suites) {
    const old = previous.suites.find((s) => s.name === suite.name);
    if (
      !old ||
      old.workbooks.length !== suite.workbooks.length ||
      old.cases.length !== suite.cases.length
    )
      throw error;
    for (const [i, [id, status, count]] of suite.workbooks.entries()) {
      if (old.workbooks[i][0] !== id || old.workbooks[i][2] !== count)
        throw error;
      track("workbooks", id, old.workbooks[i][1], status);
    }
    for (const [i, [id, f, e]] of suite.cases.entries()) {
      const [prior, file, engine] = old.cases[i];
      if (prior !== id) throw error;
      track("file", id, file, f);
      track("engine", id, engine, e);
    }
  }
  return report;
}

import { execFileSync } from "node:child_process";
import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import { z } from "zod";
import type { ComparisonPlan } from "./flat-comparison.js";
import { flatReport, stopped } from "./flat-summary.js";
import type { Scenario } from "./grid.js";
import { isolate } from "./isolate.js";
import type { Source } from "./load.js";
import type { originals } from "./originals.js";
import { prepare } from "./replay.js";

type Batch = { source: Source; copy: Source; rows: Scenario[] };
type Prepared = Source & { source: string };
export type FlatJob = { source: Prepared; copy: Prepared; rows: Scenario[] };

function bridge(args: string[], input: string) {
  try {
    const script = fileURLToPath(new URL("./flat_cli.py", import.meta.url));
    return execFileSync(
      "uv",
      ["run", "--offline", "--script", script, ...args],
      {
        env: { ...process.env, PYTHONDONTWRITEBYTECODE: "1" },
        input,
        encoding: "utf8",
        stdio: ["pipe", "pipe", "pipe"],
        timeout: 120000,
        killSignal: "SIGKILL",
        maxBuffer: 4 * 1024 * 1024,
      },
    );
  } catch {
    throw Error(
      "Could not verify local Calc checks. Check DATTAM_SOFFICE and the offline uv environment.",
    );
  }
}

const sides = ["excel", "converted"] as const;
/** Emit only typed operands. Predicates and skipped checks take no slot. */
export function probes(plans: ComparisonPlan[]) {
  return plans.flatMap((p) => sides.flatMap((k) => (p[k] ? [p[k]] : [])));
}
const response = z.strictObject({
  version: z.string().regex(/^\d{1,3}\.\d{1,3}\.\d{1,3}(?:\.\d{1,3})?$/),
  values: z.array(z.boolean()),
});
/** Consume each verified Boolean exactly once before discarding operands. */
export function applyCalc(plans: ComparisonPlan[], result: string) {
  try {
    const { version, values } = response.parse(JSON.parse(result));
    let i = 0;
    const rows = plans.map((p) => {
      const row = { ...p.row };
      for (const k of sides)
        if (p[k])
          row[k === "excel" ? "excelRule" : "convertedRule"] = values[i++]
            ? "pass"
            : "fail";
      return row;
    });
    if (i !== values.length) throw Error();
    return { version, rows };
  } catch {
    throw Error("Incomplete local Calc results");
  }
}

export function planFlat(inputs: ReturnType<typeof originals>) {
  if (!inputs?.length) throw Error("Missing original Calc sources");
  const jobs = inputs.map(({ source, kind, book }) => {
    if (kind !== "fods") throw Error("Unexpected Calc source");
    return structuredClone({
      source,
      copy: book.source,
      rows: book.cases.filter((c) => !c.skip),
    });
  });
  return () => run(jobs);
}

async function run(jobs: Batch[]) {
  const folder = mkdtempSync(join(tmpdir(), "dattam-calc-"));
  const worker = isolate<FlatJob, ComparisonPlan[]>(
    fileURLToPath(new URL("./flat-file.ts", import.meta.url)),
  );
  try {
    const requests = jobs.map(({ source, rows }) =>
      JSON.stringify({
        ...source,
        addresses: rows.map(({ sheet, ref }) => [sheet, ref]),
      }),
    );
    const hashes = bridge(["extract", folder], requests.join("\n") + "\n")
      .trimEnd()
      .split(/\r?\n/);
    if (
      hashes.length !== jobs.length ||
      hashes.some((h) => !/^[0-9a-f]{64}$/.test(h))
    )
      throw Error("Incomplete Calc extraction");
    const copies = prepare(
      jobs.map((j) => j.copy),
      folder,
    );
    const plans: ComparisonPlan[] = [];
    let interrupted = 0;
    for (const [i, { source, copy, rows }] of jobs.entries()) {
      const reply = await worker.call({
        source: {
          source: source.digest,
          path: join(folder, i + ".flat.json"),
          digest: hashes[i],
        },
        copy: {
          source: copy.digest,
          path: join(folder, i + ".json"),
          digest: copies[i],
        },
        rows,
      });
      if ("value" in reply) {
        if (reply.value.length !== rows.length)
          throw Error("Incomplete Calc observations");
        plans.push(...reply.value);
      } else {
        interrupted++;
        plans.push(...rows.map(() => ({ row: stopped })));
      }
    }
    const { version, rows } = applyCalc(
      plans,
      bridge(["compare"], JSON.stringify(probes(plans))),
    );
    return flatReport(version, jobs.length - interrupted, interrupted, rows);
  } finally {
    worker.close();
    rmSync(folder, { recursive: true, force: true });
  }
}

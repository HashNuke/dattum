import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import { aggregate, unavailable, type FileChecks } from "./assertions.js";
import { input, type InputSuite, type Source } from "./load.js";
import { prepare } from "./replay.js";
import { isolate } from "./isolate.js";
import type { originals } from "./originals.js";
import type { Scenario } from "./grid.js";
import type { Input } from "./source-comparisons.js";

type Original = ReturnType<typeof originals>;
type Prepared = Source & { source: string };
export type Comparison = {
  layout: string;
  first: Prepared;
  second: Prepared;
  cases: Scenario[];
};

/** The projection and the exact spreadsheet used to create it both have
 * independent checksums. A mismatch invalidates the run. */
export function readProjection(projection: Prepared): Input {
  const data = JSON.parse(new TextDecoder().decode(input(projection)));
  if (data.inputDigest !== projection.source)
    throw Error("Projected source changed");
  return data;
}

/** Snapshot before either reader starts. Only the supported source kinds
 * incur the cost of a second extraction and cache-free recalculation. */
export function planAssertions(suite: InputSuite, originals: Original) {
  const jobs = suite.workbooks.map((book, i) => {
    const source = originals?.[i];
    const kind = source?.kind ?? "generated";
    if (!source || kind !== "xlsx")
      return unavailable(kind, book.cases.filter((c) => !c.skip).length);
    const layout = suite.name === "poi" ? book.file.split("/")[0] : "cache";
    return structuredClone({
      layout,
      first: source.source,
      second: book.source,
      cases: book.cases,
    });
  });
  return () => run(jobs);
}
type Job = { first: Source; second: Source; cases: Scenario[]; layout: string };
async function run(jobs: (FileChecks | Job)[]) {
  const sources = jobs.flatMap((j) =>
    "first" in j ? [j.first, j.second] : [],
  );
  const folder = mkdtempSync(join(tmpdir(), "dattum-pairs-"));
  const worker = isolate<Comparison, FileChecks>(
    fileURLToPath(new URL("./compare-file.ts", import.meta.url)),
  );
  const results: FileChecks[] = [];
  try {
    const hashes = sources.length ? prepare(sources, folder) : [];
    let n = 0;
    function descriptor(s: Source): Prepared {
      const i = n++;
      return {
        source: s.digest,
        path: join(folder, i + ".json"),
        digest: hashes[i],
      };
    }
    for (const job of jobs) {
      if (!("first" in job)) {
        results.push(job);
        continue;
      }
      const { first, second, cases, layout } = job;
      const reply = await worker.call({
        first: descriptor(first),
        second: descriptor(second),
        cases,
        layout,
      });
      const eligible = cases.filter((c) => !c.skip).length;
      const checked =
        "value" in reply ? reply.value : unavailable("xlsx", eligible, true);
      if (checked.buckets.reduce((n, b) => n + b.n, 0) !== eligible)
        throw Error("Incomplete source assertions");
      results.push(checked);
    }
    return aggregate(results);
  } finally {
    worker.close();
    rmSync(folder, { recursive: true, force: true });
  }
}

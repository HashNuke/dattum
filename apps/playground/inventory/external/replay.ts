import { execFileSync } from "node:child_process";
import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import { isDeepStrictEqual } from "node:util";
import type { openFile, Source, InputSuite } from "./load.js";
import { isolate } from "./isolate.js";
import type { Projection, Outcome } from "./scoring.js";
import type { Scenario } from "./grid.js";

export type Trial = {
  source: Source;
  cases: Scenario[];
  json: string;
  jsonDigest: string;
  control: string;
};
type Prepared = Projection & {
  inputDigest: string;
  controlDigest: string;
  poisoned: number;
};
type Load =
  | Awaited<ReturnType<typeof openFile>>["load"]
  | { status: "timeout" | "terminated" };
type Result = {
  load: Load;
  file: (Outcome | "load")[];
  engine: (Outcome | "interrupted")[];
  changed: number;
};

/** The two XLSX imports must agree before the reference engine can score
 * either one. Only ordinal outcomes cross the worker boundary. */
export async function trial(request: Trial): Promise<Result> {
  // Keep the parent process independent of compiled package artifacts.
  // The evaluator resolves the checked-out TypeScript sources in isolation.
  const { input, openFile } = await import("./load.js");
  const { assess } = await import("./scoring.js");
  const { source, cases, json, control } = request;
  const view = JSON.parse(
    new TextDecoder().decode(input({ path: json, digest: request.jsonDigest })),
  ) as Prepared;
  if (view.inputDigest !== source.digest)
    throw Error("Reference changed during replay");
  let count = 0;
  for (const sheet of view.sheets) {
    const followers = new Set(sheet.followers);
    for (const [ref, value] of sheet.cells)
      if (
        followers.has(ref) ||
        (typeof value === "object" &&
          "formula" in value &&
          value.cached !== undefined)
      )
        count++;
  }
  if (count !== view.poisoned) throw Error("Control count changed");
  if (count && view.controlDigest === source.digest)
    throw Error("Unchanged control");
  const actual = await openFile(source);
  const alternate = await openFile({
    path: control,
    digest: view.controlDigest,
  });
  if (!isDeepStrictEqual(actual.load, alternate.load))
    throw Error("Control affected file loading");
  const engine = assess(view, cases);
  const file =
    actual.book && alternate.book
      ? assess(view, cases, actual.book, alternate.book)
      : engine.map(() => "load" as const);
  return { load: actual.load, engine, file, changed: view.poisoned };
}

/** Prepare the independent inputs offline in a private, disposable directory.
 * Each suite is a single batch to avoid starting Python per workbook. */
export function prepare(sources: Source[], folder: string) {
  const script = fileURLToPath(new URL("./projection.py", import.meta.url));
  let output;
  try {
    output = execFileSync(
      "uv",
      ["run", "--offline", "--script", script, folder],
      {
        input: sources.map((s) => JSON.stringify(s)).join("\n") + "\n",
        encoding: "utf8",
        stdio: ["pipe", "pipe", "pipe"],
        timeout: 60000,
        killSignal: "SIGKILL",
      },
    );
  } catch {
    throw Error(
      "Could not verify local reference inputs. Check the source pin and offline uv environment for openpyxl 3.1.5.",
    );
  }
  const hashes = output.trimEnd().split(/\r?\n/);
  if (
    hashes.length !== sources.length ||
    hashes.some((h) => !/^[a-f0-9]{64}$/.test(h))
  )
    throw Error("Incomplete independent projection");
  return hashes;
}
export type Observation = Result & { digest: string };
/** Run one verified suite with a fresh process after any deadline. A failed
 * workbook still contributes every eligible case to both measurements. */
export async function replay(suite: InputSuite) {
  const books = structuredClone(
    suite.workbooks.map(({ source, cases }) => ({ source, cases })),
  );
  const folder = mkdtempSync(join(tmpdir(), "dattam-formulas-"));
  const worker = isolate<Trial, Result>(
    fileURLToPath(new URL("./assess-file.ts", import.meta.url)),
  );
  const observations: Observation[] = [];
  try {
    const hashes = prepare(
      books.map((b) => b.source),
      folder,
    );
    for (const [i, book] of books.entries()) {
      const reply = await worker.call({
        ...book,
        json: join(folder, i + ".json"),
        jsonDigest: hashes[i],
        control: join(folder, i + ".xlsx"),
      });
      const eligible = book.cases.filter((c) => !c.skip).length;
      const result: Result =
        "value" in reply
          ? reply.value
          : {
              load: reply,
              changed: 0,
              file: Array(eligible).fill("load"),
              engine: Array(eligible).fill("interrupted"),
            };
      if (result.file.length !== eligible || result.engine.length !== eligible)
        throw Error("Incomplete workbook measurement");
      observations.push({ ...result, digest: book.source.digest });
    }
    if (observations.every((r) => r.load.status === "terminated"))
      throw Error("No evaluator process completed");
    return observations;
  } finally {
    worker.close();
    rmSync(folder, { recursive: true, force: true });
  }
}

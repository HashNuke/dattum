import { readFileSync, statSync } from "node:fs";
import { cpus, totalmem } from "node:os";
import { isDeepStrictEqual, parseArgs } from "node:util";
import { inspectSources } from "./sources.js";
import { sourceReport } from "./source-summary.js";
import { paths } from "./originals.js";
import { inventory } from "./grid.js";
import { inventoryReport, replayReport } from "./summary.js";
import { replay } from "./replay.js";
import { measure } from "./measure.js";
import { caseSet, comparison, record, save } from "./compare.js";
import { revision } from "../../revision.js";

const usage =
  "Use inventory [suite ...], paths <suite>, sources [suite ...] [--assertions [--calc]] or replay [suite ...] [--save-cases path] [--compare path]";
function options() {
  try {
    const {
      values,
      positionals: [action, ...selection],
    } = parseArgs({
      allowPositionals: true,
      options: {
        "save-cases": { type: "string" },
        compare: { type: "string" },
        calc: { type: "boolean" },
        assertions: { type: "boolean" },
      },
    });
    if (
      (action !== "inventory" &&
        action !== "replay" &&
        action !== "paths" &&
        action !== "sources") ||
      (action === "paths" && selection.length !== 1) ||
      (action !== "replay" &&
        (values.compare !== undefined || values["save-cases"] !== undefined)) ||
      (values.calc &&
        (!values.assertions ||
          (selection.length && !selection.includes("libreoffice")))) ||
      (values.assertions && action !== "sources") ||
      Object.values(values).some((v) => typeof v === "string" && !v.trim())
    )
      throw Error();
    return {
      action,
      selection,
      assertions: values.assertions,
      calc: values.calc,
      saveTo: values["save-cases"],
      compareTo: values.compare,
    };
  } catch {
    throw Error(usage);
  }
}
function previous(path: string) {
  const info = statSync(path);
  if (!info.isFile() || info.size > 64 * 1024 * 1024)
    throw Error("Choose a local comparison file up to 64 MiB");
  return readFileSync(path, "utf8");
}

/** Inventory is read-only. Replay prints only aggregate evidence to stdout.
 * A regression produces exit status 2 while retaining the current summary. */
async function run() {
  const { action, selection, saveTo, compareTo, assertions, calc } = options();
  const start = performance.now();
  const started = new Date().toISOString();
  const build = revision();
  const before = compareTo ? previous(compareTo) : undefined;
  const suites = await inventory(
    process.env.DATTUM_GRID_DIR ?? "",
    selection.length ? selection : undefined,
  );
  if (action === "paths") {
    const [suite] = suites;
    return paths(
      suite.name,
      suite.workbooks.map((b) => b.file),
    )
      .map((path) => "/" + path)
      .join("\n");
  }
  if (action === "sources") {
    const rows = [];
    for (const suite of suites)
      rows.push(
        await inspectSources(
          process.env.DATTUM_SOURCES_DIR ?? "",
          suite,
          assertions,
          calc,
        ),
      );
    if (!isDeepStrictEqual(build, revision()))
      throw Error("Build changed during source checks");
    return sourceReport(rows, build);
  }
  if (action === "inventory")
    return inventoryReport(
      suites.map((s) => s.summary),
      build,
    );
  const measurements = [],
    details = [];
  for (const suite of suites) {
    const results = await replay(suite);
    const batch = suite.workbooks.map((book, i) => ({
      ...book,
      result: results[i],
    }));
    measurements.push({ ...suite.summary, ...measure(batch) });
    if (compareTo || saveTo) details.push(caseSet(suite.name, batch));
  }
  if (!isDeepStrictEqual(build, revision()))
    throw Error("Build changed during replay");
  const result = replayReport(measurements, build, {
    node: process.version,
    platform: process.platform,
    arch: process.arch,
    cpus: cpus().length,
    memoryMiB: Math.round(totalmem() / 1048576),
    started,
    elapsedMs: Math.round(performance.now() - start),
  });
  if (details.length) {
    const current = record(build, details);
    const diff = before === undefined ? undefined : comparison(before, current);
    if (saveTo) save(saveTo, current);
    if (diff) {
      console.error(JSON.stringify(diff));
      if (diff.workbooks.lost || diff.file.lost || diff.engine.lost)
        process.exitCode = 2;
    }
  }
  return result;
}

try {
  const result = await run();
  console.log(
    typeof result === "string" ? result : JSON.stringify(result, null, 2),
  );
} catch (error) {
  console.error(
    error instanceof Error ? error.message : "Could not read the reference",
  );
  process.exitCode = 1;
}

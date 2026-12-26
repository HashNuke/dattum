import { statSync, readFileSync } from "node:fs";
import { compareReports, limit } from "./src/bench/compare.ts";
try {
  const paths = process.argv.slice(2);
  if (paths.length !== 2) throw Error("Expected baseline.json candidate.json");
  const [before, after] = paths.map((path) => {
    const stat = statSync(path);
    if (!stat.isFile() || stat.size > limit)
      throw Error("Expected JSON files up to 2 MiB");
    return JSON.parse(readFileSync(path, "utf8")) as unknown;
  });
  const comparison = compareReports(before, after);
  console.log(JSON.stringify(comparison, null, 2));
  if (comparison.status !== "comparable") process.exitCode = 1;
} catch (error) {
  console.error(String(error).slice(0, 500));
  process.exitCode = 1;
}

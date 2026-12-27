import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { format } from "prettier";
import { checkSummary, collectReport, summary } from "./report.js";

const [directory, mode, ...extra] = process.argv.slice(2);
if (
  !directory ||
  extra.length ||
  (mode && !["--check", "--update"].includes(mode))
)
  throw Error(
    "Use npm run inventory:xlsx -- <source-directory> [--check | --update]",
  );
const target = new URL("../src/schema-summary.json", import.meta.url);
const report = collectReport((file) => readFileSync(join(directory, file)));
if (!mode) {
  process.stdout.write(JSON.stringify(report) + "\n");
} else {
  const sample = summary(report.schemas);
  if (mode === "--check") checkSummary(sample, readFileSync(target, "utf8"));
  else
    writeFileSync(
      target,
      await format(JSON.stringify(sample), { parser: "json" }),
    );
  const count = report.schemas.reduce((n, f) => n + f.nodes.length, 0);
  const unresolved = report.references.filter((r) => r.to === "unresolved");
  console.log(
    report.schemas.length +
      " files, " +
      count +
      " XSD nodes, " +
      report.references.length +
      " references, " +
      unresolved.length +
      " unresolved",
  );
}

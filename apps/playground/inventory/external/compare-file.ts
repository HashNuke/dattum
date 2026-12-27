import { readProjection, type Comparison } from "./assertion-run.js";
import { inspectPair } from "./source-comparisons.js";
import { countCases, type FileChecks } from "./assertions.js";

// Keep projection values and third-party expressions inside this worker.
process.on("message", ({ layout, first, second, cases }: Comparison) => {
  try {
    const outcome = inspectPair(
      layout,
      readProjection(first),
      readProjection(second),
      cases,
    );
    const value: FileChecks = {
      kind: "xlsx",
      extra: outcome.extra,
      buckets: countCases(outcome.cases),
    };
    process.send?.({ value });
  } catch {
    process.send?.({ failed: true });
  }
});

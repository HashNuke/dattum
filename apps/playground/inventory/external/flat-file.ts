import { readProjection } from "./assertion-run.js";
import type { FlatJob } from "./flat-run.js";
import { input } from "./load.js";
import { inspectFlat } from "./flat-rows.js";

// The parent receives the two scalar probe operands and categorical
// observations. Keep both workbooks and all formula text in the child.
process.on("message", ({ source, copy, rows }: FlatJob) => {
  try {
    const data = JSON.parse(new TextDecoder().decode(input(source)));
    if (data.inputDigest !== source.source) throw Error();
    const value = inspectFlat(readProjection(copy), rows, data.answers);
    process.send?.({ value });
  } catch {
    process.send?.({ failed: true });
  }
});

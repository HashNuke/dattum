import { inventory } from "./grid.js";
import { inventoryReport } from "./summary.js";
import { revision } from "../../revision.js";

/** Read local sources only. Redirect stdout outside the repository. */
async function run() {
  const [action, ...selection] = process.argv.slice(2);
  if (action !== "inventory")
    throw Error(
      "Use npm run --silent bench:compatibility -- inventory [suite ...]",
    );
  const suites = await inventory(
    process.env.DATTAM_GRID_DIR ?? "",
    selection.length ? selection : undefined,
  );
  return inventoryReport(
    suites.map((s) => s.summary),
    revision(),
  );
}

try {
  console.log(JSON.stringify(await run(), null, 2));
} catch (error) {
  console.error(
    error instanceof Error ? error.message : "Could not read the reference",
  );
  process.exitCode = 1;
}

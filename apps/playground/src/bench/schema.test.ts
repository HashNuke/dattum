import { it, expect } from "vitest";
import { schemaWorkload } from "./schema";
it("validates the first and last failures and measures conversion without committing invalid data", () => {
  const r = schemaWorkload(200);
  expect(r).toMatchObject({
    scenario: "schema.validate",
    rows: 200,
    early: 0,
    late: 199,
    rejectedMigrations: [0, 199],
    checked: 200,
    revision: 1,
    peakMemoryBytes: null,
  });
  expect(Object.keys(r.timings)).toEqual([
    "initial",
    "early",
    "late",
    "preview",
    "commit",
  ]);
});

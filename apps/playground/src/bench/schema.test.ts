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
import { sortWorkload } from "./schema";
it("checks source IDs, ties and revision after strict sort and reset", () => {
  const r = sortWorkload(200);
  expect(r.scenario).toBe("records.sort");
  expect(r.checked).toBe(200);
  expect(Object.keys(r.timings)).toEqual(["ascending", "descending", "reset"]);
});
import { dirtyWorkload } from "./schema";
it("counts dirty edits and retains the edit made after the checkpoint", () => {
  const r = dirtyWorkload(200);
  expect(r.count).toBe(100);
  expect(r.remaining).toBe(1);
  expect(r.checked).toBe(200);
  expect(Object.keys(r.timings)).toEqual([
    "baseline",
    "tracked",
    "acknowledge",
  ]);
});

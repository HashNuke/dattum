import { it, expect } from "vitest";
import { reviewWorkload } from "./change-review";

it("compares the same edits and repeated styles and bounds reads even when every row changes", () => {
  const data = reviewWorkload(300);
  expect(data).toMatchObject({
    scenario: "worksheet.changes",
    rows: 300,
    changed: 301,
    details: 100,
    reads: 20,
    styles: 20,
    styleRanges: 512,
    found: "Z300",
    afterUndo: 1,
    afterRedo: 0,
  });
  for (const key of [
    "plainMs",
    "trackedMs",
    "readMs",
    "plainStyleMs",
    "trackedStyleMs",
    "acceptMs",
    "jumpMs",
  ] as const)
    expect(data[key]).toBeGreaterThanOrEqual(0);
});

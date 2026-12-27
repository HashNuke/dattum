import { it, expect } from "vitest";
import { mergeWorkload } from "./worksheet-merge";

it("reviews a full merge at the used edge and verifies every value through history", () => {
  const report = mergeWorkload(300);
  expect(report).toMatchObject({
    scenario: "worksheet.merge",
    rows: 300,
    range: "A45:IV300",
    removed: 65535,
    steps: 1,
    restored: 65535,
    retained: 45,
    revision: 3,
  });
  for (const ms of [
    report.setupMs,
    report.reviewMs,
    report.commitMs,
    report.undoMs,
    report.redoMs,
    report.checkMs,
  ])
    expect(ms).toBeGreaterThanOrEqual(0);
});

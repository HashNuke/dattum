import { it, expect } from "vitest";
import { tableWorkload } from "./named-tables";
it("validates the calculated row count and one undivided history entry before reporting", () => {
  const report = tableWorkload(200);
  expect(report).toMatchObject({
    scenario: "worksheet.table",
    rows: 200,
    formulas: 200,
    createdSteps: 1,
    historyCells: 200,
    total: 1200,
    recalculated: 12,
    appended: 10,
    restored: true,
  });
  for (const ms of [
    report.setupMs,
    report.reviewMs,
    report.createMs,
    report.checkMs,
    report.editMs,
    report.appendMs,
    report.undoMs,
    report.disposeMs,
  ])
    expect(ms).toBeGreaterThanOrEqual(0);
});

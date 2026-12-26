import { expect, it } from "vitest";
import { traceWorkload } from "./trace";

it("checks a bounded trace, an exact edit and a restored graph before reporting times", () => {
  const report = traceWorkload(200);
  expect(report).toMatchObject({
    scenario: "formula.trace",
    rows: 200,
    formulas: 200,
    pageSize: 25,
    pointSamples: 100,
    result: 4,
    restored: 2,
  });
  for (const value of [
    report.indexMs,
    report.pointP95Ms,
    report.columnMs,
    report.reviewMs,
    report.applyMs,
    report.refreshMs,
    report.undoMs,
  ]) {
    expect(Number.isFinite(value) && value >= 0).toBe(true);
  }
});

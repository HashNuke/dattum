import { expect, it } from "vitest";
import { worksheetPivotWorkload } from "./worksheet-pivots";

it("checks a formula source, full and filtered totals, stale reads and physical contributors", () => {
  const report = worksheetPivotWorkload(200);
  expect(report).toMatchObject({
    scenario: "worksheet.pivot",
    rows: 200,
    groups: 32,
    formats: 1024,
    total: 1200,
    references: 800,
    filtered: 600,
    refreshed: 606,
    contributors: 100,
    first: 1,
    last: 200,
    staleChecks: 10000,
    refused: true,
    retired: true,
  });
  for (const value of [
    report.setupMs,
    report.bindMs,
    report.aggregateMs,
    report.firstPageMs,
    report.filterMs,
    report.editMs,
    report.staleMs,
    report.refreshMs,
    report.lastPageMs,
    report.jumpMs,
    report.disposeMs,
  ])
    expect(value).toBeGreaterThanOrEqual(0);
});

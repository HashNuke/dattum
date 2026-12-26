import { expect, it } from "vitest";
import { listWorkload } from "./lists";

it("checks actual visible copy, physical edit, unrelated refresh and cleanup in each list run", () => {
  const report = listWorkload(200);
  expect(report).toMatchObject({
    scenario: "worksheet.list",
    rows: 200,
    matches: 50,
    firstId: "200",
    copiedCells: 75,
    afterEdit: 49,
    restored: 50,
    closed: true,
  });
  for (const ms of [
    report.setupMs,
    report.openMs,
    report.sortMs,
    report.filterMs,
    report.copyMs,
    report.editMs,
    report.unrelatedMs,
    report.undoMs,
    report.disposeMs,
  ])
    expect(ms).toBeGreaterThanOrEqual(0);
});

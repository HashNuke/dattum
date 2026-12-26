import { expect, it } from "vitest";
import { clearWorkload } from "./worksheet-clear";

it("checks sparse row and column clears with a full layout and an undo at the sheet edge", async () => {
  const report = await clearWorkload(300);
  expect(report).toMatchObject({
    scenario: "worksheet.clear",
    rows: 300,
    merges: 256,
    cleared: 300,
    steps: 1,
    restored: 300,
    total: 45150,
  });
  for (const ms of [
    report.setupMs,
    report.rowMs,
    report.clearMs,
    report.undoMs,
    report.checkMs,
  ])
    expect(ms).toBeGreaterThanOrEqual(0);
});

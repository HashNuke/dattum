import { expect, it } from "vitest";
import { insertPairWorkload } from "./worksheet-insert";
it("validates a counted move, undo, redo, shifted owner and cross-sheet total", () => {
  const report = insertPairWorkload(200);
  expect(report).toMatchObject({
    scenario: "worksheet.insert",
    rows: 200,
    moved: 200,
    formulas: 2,
    steps: 1,
    total: 20100,
    restored: 20100,
    recalculated: 20107,
  });
  for (const value of [
    report.previewMs,
    report.commitMs,
    report.undoMs,
    report.redoMs,
    report.editMs,
  ])
    expect(value).toBeGreaterThanOrEqual(0);
});

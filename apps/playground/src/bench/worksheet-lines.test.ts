import { expect, it } from "vitest";
import { insertPairWorkload, deletePairWorkload } from "./worksheet-lines";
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

it("removes exactly rows 2–3, restores them, redoes and edits the new A2", () => {
  const report = deletePairWorkload(200);
  expect(report).toMatchObject({
    scenario: "worksheet.delete",
    rows: 200,
    moved: 198,
    formulas: 2,
    steps: 1,
    removed: 2,
    total: 20095,
    restored: 20100,
    recalculated: 20102,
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

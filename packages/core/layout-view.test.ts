import { it, expect } from "vitest";
import {
  createSpreadsheet,
  createWorkbook,
  createWorkbookPresenter,
  copySelection,
} from "./src/index.js";
it("routes selection through a merge anchor, skips its spans and rejects clipboard loss", () => {
  const e = createSpreadsheet({
      workbook: createWorkbook([{ id: "s", name: "Sales" }]),
    }),
    p = createWorkbookPresenter(e);
  p.select({ row: 1, column: 1 });
  e.applyLayout(0, [
    { sheetId: "s", kind: "merge", row: 0, column: 0, rows: 2, columns: 2 },
  ]);
  expect(p.getSnapshot().selection).toEqual({ row: 0, column: 0 });
  expect(() => copySelection(p)).toThrow(/merged/);
  expect(p.previewPaste("x")).toBe(false);
  p.move(0, 1, false);
  expect(p.getSnapshot().selection.column).toBe(2);
  p.move(0, -1, false);
  expect(p.getSnapshot().selection.column).toBe(0);
  p.move(1, 0, false);
  expect(p.getSnapshot().selection.row).toBe(2);
  p.select({ row: 1, column: 1 });
  expect(p.getSnapshot().selection).toEqual({ row: 0, column: 0 });
  const first = p.project(1, 1).rows[0].cells[0];
  expect(first.span).toMatchObject({ rows: 1, columns: 1 });
});
it("keeps the anchor after unmerge and expands formatting across intersecting merges", () => {
  const e = createSpreadsheet({
      workbook: createWorkbook([{ id: "s", name: "Sales" }]),
    }),
    p = createWorkbookPresenter(e);
  const merge = {
    sheetId: "s",
    kind: "merge",
    row: 0,
    column: 0,
    rows: 2,
    columns: 2,
  } as const;
  e.applyLayout(0, [merge]);
  p.select({ row: 1, column: 1 });
  expect(p.getSnapshot().formatRange).toEqual({
    row: 0,
    column: 0,
    rows: 2,
    columns: 2,
  });
  p.move(0, 1, true);
  expect(p.getSnapshot().formatRange).toEqual({
    row: 0,
    column: 0,
    rows: 2,
    columns: 3,
  });
  e.applyLayout(1, [{ sheetId: "s", kind: "unmerge", row: 0, column: 0 }]);
  expect(p.getSnapshot().selection).toEqual({ row: 0, column: 0 });
});

import { it, expect } from "vitest";
import {
  createSpreadsheet,
  createWorkbook,
  createWorkbookPresenter,
  projectWorksheetOrder,
} from "./src/index.js";
const area = { row: 0, column: 1, rows: 5, columns: 2, header: true };
const workbook = createWorkbook([
  {
    id: "a",
    name: "Inventory",
    cells: [
      { row: 0, column: 1, value: "Stock" },
      { row: 1, column: 1, value: 10 },
      { row: 2, column: 1, value: 2 },
      { row: 3, column: 1, value: 2 },
      { row: 3, column: 2, value: { formula: "B4+1", cached: 3 } },
    ],
  },
]);
it("orders source rows and edits original addresses without rewriting formulas", () => {
  const editor = createSpreadsheet({ workbook });
  const p = createWorkbookPresenter(editor);
  p.select({ row: 2, column: 1 });
  p.extend({ row: 3, column: 2 });
  const ordered = () =>
    projectWorksheetOrder(p.getSnapshot(), area, {
      column: 1,
      descending: false,
    });
  const view = ordered();
  expect(view.rows.map((r) => r.row)).toEqual([2, 3, 1, 4]);
  expect(view.rows[1].cells[1]).toMatchObject({
    selected: true,
    text: "3",
    row: 3,
    column: 2,
  });
  expect(view.headers[1].disabled).toMatch(/formula/i);
  expect(editor.getWorkbook()).toBe(workbook);
  p.select(view.rows[0].cells[0]);
  p.draft("20");
  p.commit();
  expect(ordered().rows.map((r) => r.row)).toEqual([3, 1, 2, 4]);
  expect(ordered().rows[2].cells[0].selected).toBe(true);
  expect(
    projectWorksheetOrder(p.getSnapshot(), area).rows.map((r) => r.row),
  ).toEqual([1, 2, 3, 4]);
  p.undo();
  expect(ordered().rows.map((r) => r.row)).toEqual([2, 3, 1, 4]);
  p.dispose();
});
it("reports an unavailable key and blocks clipped areas", () => {
  const p = createWorkbookPresenter(createSpreadsheet({ workbook }));
  const view = projectWorksheetOrder(p.getSnapshot(), area, {
    column: 2,
    descending: true,
  });
  expect(view.reason).toMatch(/formula/i);
  expect(view.rows.map((r) => r.row)).toEqual([1, 2, 3, 4]);
  expect(() =>
    projectWorksheetOrder(p.getSnapshot(), { ...area, column: 16383 }),
  ).toThrow();
  p.dispose();
});

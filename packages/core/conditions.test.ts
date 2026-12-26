import { it, expect } from "vitest";
import {
  createWorkbook,
  createSpreadsheet,
  createWorkbookPresenter,
  createDirtyTracker,
  conditionalStyle,
  appearanceAt,
  createCalculation,
} from "./src/index.js";
const a = { row: 0, column: 0, sheetId: "s" },
  b = { ...a, column: 1 };
const base = { ...a, rows: 2, columns: 2 };
const first = {
  ...base,
  expression: "$A1>$C$1",
  appearance: { fill: "#112233" },
};
const second = {
  ...base,
  expression: "A$1>=1",
  appearance: { fill: "#224466", bold: true },
};
function setup() {
  return createSpreadsheet({
    workbook: createWorkbook([
      {
        id: "s",
        name: "Sales",
        cells: [
          { ...a, value: 2 },
          { ...b, value: 1 },
          { ...a, column: 2, value: 1 },
          { ...a, row: 1, value: 0 },
        ],
      },
    ]),
  });
}
it("combines higher priority matches with mixed anchors and updates on edits", () => {
  const e = setup(),
    d = createDirtyTracker(e),
    p = createWorkbookPresenter(e),
    calc = createCalculation(e);
  e.setConditions(0, [first, second]);
  const at = () => conditionalStyle(e.getWorkbook(), b);
  expect(at()).toMatchObject({
    matches: [0, 1],
    appearance: { bold: true, fill: "#112233" },
  });
  expect(conditionalStyle(e.getWorkbook(), { ...b, row: 1 }).matches).toEqual([
    1,
  ]);
  expect(appearanceAt(e.getWorkbook(), b)).toBeUndefined();
  expect(p.project(2, 2).rows[0].cells[1].appearance).toEqual(at().appearance);
  expect(d.getSnapshot()).toMatchObject({
    dirty: true,
    count: 0,
    conditions: true,
  });
  expect(
    calc
      .dependencies()
      .dependents({ sheetId: "s", area: "A1", revision: 1, limit: 10 })
      .incomplete,
  ).toBe(true);
  e.setConditions(1, [{ ...first, stop: true }, second]);
  expect(at().matches).toEqual([0]);
  e.apply(2, [{ ...a, column: 2, value: 3 }]);
  expect(at().matches).toEqual([1]);
  e.undo();
  e.undo();
  e.undo();
  expect(d.getSnapshot().dirty).toBe(false);
  e.redo();
  expect(at().matches).toEqual([0, 1]);
});
it("blocks unsafe structures and refuses unsupported expressions, ranges or stale caches", () => {
  const e = setup();
  for (const expression of [
    "INDIRECT(A1)>0",
    "A1:B2>1",
    "Missing!A1>2",
    "XFD1>0",
    "A1+2",
  ])
    expect(() => e.setConditions(0, [{ ...first, expression }])).toThrow();
  e.setConditions(0, [first]);
  expect(() =>
    e.previewReferences({
      kind: "insert",
      axis: "row",
      before: 0,
      sheetId: "s",
      revision: 1,
    }),
  ).toThrow(/conditional/);
  e.applyFormulas(1, [{ ...a, formula: "1+2" }]);
  expect(conditionalStyle(e.getWorkbook(), b)).toMatchObject({
    matches: [],
    errors: [0],
  });
  const reject = e.registerValidator((_, __, ___, ____, rules) =>
    rules ? [{ field: "rules", code: "locked", message: "locked" }] : [],
  );
  expect(() => e.setConditions(2, [])).toThrow(/locked/);
  reject();
  const clone = createSpreadsheet({
    workbook: structuredClone(e.getWorkbook()),
  });
  expect(clone.getWorkbook().conditions).toEqual([first]);
});

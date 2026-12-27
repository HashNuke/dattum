import { expect, it } from "vitest";
import {
  createAuthoredWorkbook,
  createCalculation,
  createWorkbook,
  parseAddress,
  readStoredCell,
} from "./src/index.js";

const at = (sheetId: string, cell: string) => ({
  sheetId,
  ...parseAddress(cell),
});

const value = (n: number) => ({ ...parseAddress("B2"), value: n });
function setup(cached = false) {
  const formula = (source: string) => ({
    ...parseAddress("C2"),
    value: { formula: source, ...(cached ? { cached: 999 } : {}) },
  });
  return createAuthoredWorkbook({
    source: "new",
    sheets: true,
    formulas: true,
    workbook: createWorkbook([
      {
        id: "r",
        name: "Rates",
        visibility: "hidden",
        cells: [value(3), formula("SUM(Orders!B1:B2)*2")],
      },
      {
        id: "o",
        name: "Orders",
        cells: [value(5), formula("'Sheet 1'!B2+B2")],
      },
      {
        id: "sheet-1",
        name: "Sheet 1",
        visibility: "veryHidden",
        cells: [value(7), formula("B2*2")],
      },
      { id: "c", name: "Catalog", cells: [value(11), formula("Rates!C2+B2")] },
    ]),
  });
}
it("reserves hidden names and IDs across append, undo and redo", () => {
  const { editor, sheets } = setup();
  const original = editor.getWorkbook().sheets;
  const { sheetId } = sheets.add(0);
  expect(sheetId).not.toBe("sheet-1");
  const after = editor.getWorkbook().sheets;
  expect(after.slice(0, 4)).toEqual(original);
  expect(after[4]).toMatchObject({ name: "Sheet 2", id: sheetId });
  expect(after.map((s) => s.visibility)).toEqual([
    "hidden",
    undefined,
    "veryHidden",
    undefined,
    undefined,
  ]);
  expect(editor.undo()).toBe(true);
  expect(editor.getWorkbook().sheets).toEqual(original);
  expect(editor.redo()).toBe(true);
  expect(editor.getWorkbook().sheets).toEqual(after);
});
it("calculates through hidden range owners and precedents after edits and rollback", () => {
  const { editor } = setup(true);
  const calc = createCalculation(editor);
  const values = () =>
    ["r", "o", "sheet-1", "c"].map((id) => calc.read(at(id, "C2")));
  try {
    expect(values()).toEqual([10, 12, 14, 21]);
    const impact = calc
      .dependencies()
      .dependents({ sheetId: "o", area: "B2", revision: 0, limit: 10 });
    expect(impact.matches.map(({ owner }) => owner)).toContainEqual(
      at("r", "C2"),
    );
    editor.apply(0, [{ ...at("o", "B2"), value: 8 }]);
    expect(values()).toEqual([16, 15, 14, 27]);
    editor.apply(1, [{ ...at("sheet-1", "B2"), value: 9 }]);
    expect(values()).toEqual([16, 17, 18, 27]);
    expect(editor.getWorkbook().sheets[2].visibility).toBe("veryHidden");
    expect(
      readStoredCell(editor.getWorkbook().sheets[0], parseAddress("C2")),
    ).toEqual({ formula: "SUM(Orders!B1:B2)*2", cached: 999 });
    editor.undo();
    editor.undo();
    expect(values()).toEqual([10, 12, 14, 21]);
    editor.redo();
    expect(values()).toEqual([16, 15, 14, 27]);
  } finally {
    calc.dispose();
  }
});
it.each(["row", "column"] as const)(
  "retains worksheet state through %s insertion and cross-sheet rewrites",
  (axis) => {
    const { editor } = setup();
    const before = editor.getWorkbook().sheets;
    const token = editor.previewReferences({
      kind: "insert",
      axis,
      sheetId: "r",
      before: 1,
      revision: 0,
    }).token;
    editor.commitReferences(token);
    const after = editor.getWorkbook().sheets;
    expect(after[0].visibility).toBe("hidden");
    expect(after[2].visibility).toBe("veryHidden");
    expect(readStoredCell(after[3], parseAddress("C2"))).toEqual({
      formula: axis === "row" ? "Rates!C3+B2" : "Rates!D2+B2",
    });
    editor.undo();
    expect(editor.getWorkbook().sheets.map((s) => s.visibility)).toEqual(
      before.map((s) => s.visibility),
    );
    editor.redo();
    expect(editor.getWorkbook().sheets).toEqual(after);
  },
);

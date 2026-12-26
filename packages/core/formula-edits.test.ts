import { it, expect } from "vitest";
import {
  createSpreadsheet,
  createWorkbook,
  readStoredCell,
  createDirtyTracker,
} from "./src/index.js";
const a = { sheetId: "s", row: 0, column: 0 },
  b = { ...a, column: 1 };
const workbook = createWorkbook([
  {
    id: "s",
    name: "Sales",
    cells: [
      { ...a, value: 1 },
      { ...b, value: { formula: "A1*2", cached: 2 } },
    ],
  },
]);
it("edits formula source in the same revision and undo history as literal changes", () => {
  const editor = createSpreadsheet({ workbook });
  const dirty = createDirtyTracker(editor);
  expect(editor.applyFormulas(0, [{ ...b, formula: "A1+3" }])).toBe(1);
  expect(readStoredCell(editor.getWorkbook().sheets[0], b)).toEqual({
    formula: "A1+3",
  });
  expect(dirty.hasCell(b)).toBe(true);
  expect(editor.apply(1, [{ ...a, value: 2 }])).toBe(2);
  expect(editor.undo()).toBe(true);
  expect(dirty.hasCell(b)).toBe(true);
  expect(editor.undo()).toBe(true);
  expect(dirty.hasCell(b)).toBe(false);
  expect(editor.getWorkbook().sheets).toEqual(workbook.sheets);
  expect(editor.redo()).toBe(true);
  expect(editor.applyFormulas(5, [{ ...b, formula: "A1+3" }])).toBe(5);
  expect(editor.applyFormulas(5, [{ ...b, formula: undefined }])).toBe(6);
  expect(readStoredCell(editor.getWorkbook().sheets[0], b)).toBeUndefined();
  expect(editor.undo()).toBe(true);
  expect(readStoredCell(editor.getWorkbook().sheets[0], b)).toEqual({
    formula: "A1+3",
  });
});
it("validates the entire proposal and cannot bypass ordinary read-only writes", () => {
  const editor = createSpreadsheet({ workbook });
  for (const formula of ["1+", "=A1", "UNKNOWN(A1)"]) {
    expect(() =>
      editor.applyFormulas(0, [
        { ...a, formula: "1" },
        { ...b, formula },
      ]),
    ).toThrow();
    expect(editor.getWorkbook()).toBe(workbook);
  }
  expect(() =>
    editor.apply(0, [{ ...a, value: { formula: "1" } as never }]),
  ).toThrow();
  const release = editor.registerValidator((changes) =>
    changes.some((c) => c.column === 1)
      ? [{ code: "protected", message: "Protected", field: "column" }]
      : [],
  );
  expect(() => editor.applyFormulas(0, [{ ...b, formula: "3" }])).toThrow();
  release();
  editor.applyFormulas(0, [{ ...a, formula: "5" }]);
  editor.undo();
  expect(editor.getWorkbook().sheets).toEqual(workbook.sheets);
});
it("guards formula capture against nested edits and custom iterators", () => {
  const editor = createSpreadsheet({ workbook });
  const request = {
    ...a,
    get formula() {
      editor.apply(0, [{ ...a, value: 2 }]);
      return "1+";
    },
  };
  expect(() => editor.applyFormulas(0, [request])).toThrow();
  expect(editor.getChangeRevision()).toBe(0);
});

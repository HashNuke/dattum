import { expect, it } from "vitest";
import {
  createAuthoredWorkbook,
  createWorkbook,
  createWorkbookEditor,
  createWorkbookPresenter,
  visibleSheets,
  SheetVisibilityError,
} from "./src/index.js";

const workbook = createWorkbook([
  { id: "a", name: "Sales" },
  { id: "b", name: "Summary" },
  { id: "c", name: "Internal", visibility: "veryHidden" },
]);
const options = { source: "new" as const, workbook };

it("keeps visibility, typed entry, sheet creation and trusted formulas independent", () => {
  expect(createWorkbookEditor(workbook)).not.toHaveProperty("visibility");
  for (const flags of [
    {},
    { sheets: true },
    { sheets: true, formulas: true },
    { visibility: false },
  ]) {
    expect(createAuthoredWorkbook({ ...options, ...flags })).not.toHaveProperty(
      "visibility",
    );
  }
  const { visibility, editor, entry, ...other } = createAuthoredWorkbook({
    ...options,
    visibility: true,
  });
  expect(visibility.editor).toBe(editor);
  expect(editor).not.toHaveProperty("visibility");
  expect(entry).not.toHaveProperty("applyFormula");
  expect(other).toEqual({});
  expect(Object.isFrozen(visibility)).toBe(true);
  const p = createWorkbookPresenter(editor, { entry });
  try {
    visibility.hide(0, "a");
    expect(p.getSnapshot().sheetId).toBe("b");
    expect(visibility.listHidden()).toEqual([{ id: "a", label: "Sales" }]);
    expect(() => visibility.hide(1, "b")).toThrow(SheetVisibilityError);
    expect(() => visibility.show(1, "c")).toThrow(
      expect.objectContaining({ code: "unavailable" }),
    );
    visibility.show(1, "a");
    expect(visibleSheets(editor.getWorkbook()).map((s) => s.id)).toEqual([
      "a",
      "b",
    ]);
  } finally {
    p.dispose();
  }
});

it("interleaves all three optional actions with history on a single editor", () => {
  const { visibility, editor, entry, sheets } = createAuthoredWorkbook({
    ...options,
    visibility: true,
    formulas: true,
    sheets: true,
  });
  const { sheetId } = sheets.add(0);
  entry.applyFormula(1, { sheetId, row: 0, column: 0 }, "1+2");
  visibility.hide(2, sheetId);
  expect(visibility.getSnapshot()).toMatchObject({ revision: 3, hidden: 1 });
  expect(editor.undo()).toBe(true);
  expect(editor.undo()).toBe(true);
  expect(editor.undo()).toBe(true);
  expect(visibility.listHidden()).toEqual([]);
  expect(editor.getWorkbook().sheets).toEqual(workbook.sheets);
  expect(editor.redo()).toBe(true);
  expect(editor.redo()).toBe(true);
  expect(editor.redo()).toBe(true);
  expect(visibility.listHidden()).toEqual([{ id: sheetId, label: "Sheet 1" }]);
});

it("rejects invalid options and imported provenance on exact, owned, and cloned snapshots", () => {
  expect(() =>
    createAuthoredWorkbook({ ...options, visibility: 1 as unknown as true }),
  ).toThrow(/Boolean visibility/);
  const marked = {
    ...workbook,
    sourceHiddenSheets: { hidden: 1, veryHidden: 0 },
  };
  const shown = { ...marked, sheets: visibleSheets(workbook) };
  for (const source of [
    marked,
    shown,
    createWorkbookEditor(shown).getWorkbook(),
    structuredClone(shown),
  ]) {
    expect(() =>
      createAuthoredWorkbook({
        ...options,
        workbook: source,
        visibility: true,
      }),
    ).toThrow(/imported/i);
  }
});

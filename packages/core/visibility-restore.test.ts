import { expect, it } from "vitest";
import {
  createAuthoredWorkbook,
  createRestorableWorkbook,
  createWorkbook,
  createWorkbookEditor,
  createWorkbookPresenter,
  visibleSheets,
} from "./src/index.js";

const original = createWorkbook([
  { id: "rates", name: "Rates", visibility: "hidden" },
  { id: "visible", name: "Visible" },
  { id: "internal", name: "Internal", visibility: "veryHidden" },
]);
const workbook = {
  ...original,
  sourceHiddenSheets: { hidden: 1, veryHidden: 1 },
};

it("creates a fresh editor with only Show after an importer explicitly checks file restrictions", () => {
  const existing = createWorkbookEditor(workbook);
  const { editor, visibility, ...other } = createRestorableWorkbook({
    source: "unprotected-import",
    workbook: existing.getWorkbook(),
  });
  expect(editor).not.toBe(existing);
  expect(visibility.editor).toBe(editor);
  expect(other).toEqual({});
  expect(visibility).not.toHaveProperty("hide");
  expect(existing).not.toHaveProperty("visibility");
  expect(visibility.listHidden()).toEqual([{ id: "rates", label: "Rates" }]);
  const p = createWorkbookPresenter(editor);
  const separate = createWorkbookPresenter(existing);
  try {
    p.draft("pending");
    expect(() => visibility.show(0, "rates")).toThrow(
      expect.objectContaining({ code: "pending" }),
    );
    p.cancel();
    visibility.show(0, "rates");
    expect(p.getSnapshot()).toMatchObject({ sheetId: "visible", revision: 1 });
    p.activate("rates");
    expect(p.getSnapshot().sheetId).toBe("rates");
    expect(visibleSheets(existing.getWorkbook())).toHaveLength(1);
    expect(editor.getWorkbook().sourceHiddenSheets).toEqual(
      workbook.sourceHiddenSheets,
    );
    expect(() =>
      createAuthoredWorkbook({
        source: "new",
        visibility: true,
        workbook: structuredClone(editor.getWorkbook()),
      }),
    ).toThrow(/imported/i);
    expect(() => visibility.show(1, "internal")).toThrow(
      expect.objectContaining({ code: "unavailable" }),
    );
    expect(editor.undo()).toBe(true);
    expect(p.getSnapshot()).toMatchObject({ sheetId: "visible", revision: 2 });
    expect(separate.getSnapshot()).toMatchObject({
      sheetId: "visible",
      revision: 0,
    });
  } finally {
    p.dispose();
    separate.dispose();
  }
});
it("requires the import assertion and at least one ordinarily hidden worksheet", () => {
  for (const source of ["new", "import", undefined, true]) {
    expect(() =>
      createRestorableWorkbook({
        source: source as "unprotected-import",
        workbook,
      }),
    ).toThrow(/unprotected/i);
  }
  const noTarget = createWorkbook([
    { id: "a", name: "Home" },
    { id: "b", name: "Internal", visibility: "veryHidden" },
  ]);
  expect(() =>
    createRestorableWorkbook({
      source: "unprotected-import",
      workbook: noTarget,
    }),
  ).toThrow(/no hidden/i);
});

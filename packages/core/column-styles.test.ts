import { it, expect } from "vitest";
import {
  createAuthoredWorkbook,
  createWorkbook,
  numberFormatAt,
  readStoredCell,
} from "./src/index.js";
const a = { sheetId: "s", column: 0, row: 0 };
const column = { ...a, rows: 1048576, columns: 1, code: "0.0%" } as const;
function fixture() {
  return createAuthoredWorkbook({
    source: "new",
    workbook: createWorkbook([
      { id: "s", name: "Rates", cells: [{ ...a, value: "Rate" }] },
    ]),
  });
}
it("keeps a sparse column on row insertion including the first and last boundary", () => {
  const { editor: e, entry } = fixture();
  e.applyFormats(0, [column, { ...column, row: 1, rows: 1, code: "General" }]);
  const insert = (before: number) => {
    const preview = e.previewReferences({
      kind: "insert",
      axis: "row",
      before,
      sheetId: "s",
      revision: e.getChangeRevision(),
    });
    e.commitReferences(preview.token);
  };
  insert(0);
  expect(e.getWorkbook().formats).toEqual([
    column,
    { ...column, row: 2, rows: 1, code: "General" },
  ]);
  expect(numberFormatAt(e.getWorkbook(), a)).toBe("0.0%");
  e.undo();
  expect(numberFormatAt(e.getWorkbook(), { ...a, row: 1 })).toBe("General");
  e.redo();
  insert(1048575);
  const last = { ...a, row: 1048575 };
  entry.apply(e.getChangeRevision(), last, "10");
  expect(readStoredCell(e.getWorkbook().sheets[0], last)).toBe(0.1);
  expect(e.getWorkbook().sheets[0].columns).toBe(1);
  expect(e.getWorkbook().formats).toHaveLength(2);
});
it("moves column defaults on a preceding column insertion and extends a span internally", () => {
  const { editor: e } = fixture();
  e.applyFormats(0, [{ ...column, columns: 2 }]);
  for (const before of [0, 2])
    e.commitReferences(
      e.previewReferences({
        kind: "insert",
        axis: "column",
        before,
        sheetId: "s",
        revision: e.getChangeRevision(),
      }).token,
    );
  expect(e.getWorkbook().formats).toEqual([
    { ...column, column: 1, columns: 3 },
  ]);
  e.undo();
  expect(e.getWorkbook().formats).toEqual([
    { ...column, column: 1, columns: 2 },
  ]);
});

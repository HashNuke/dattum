import { expect, it } from "vitest";
import {
  createWorkbook,
  createWorkbookEditor,
  readStoredCell,
  restoreWorkbook,
  type Workbook,
} from "./src/index.js";

const source = createWorkbook(
  [
    {
      id: "s",
      name: "Sales",
      visibility: "hidden",
      cells: [
        { row: 0, column: 0, value: "Count" },
        { row: 1, column: 0, value: { formula: "2+3", cached: 77 } },
      ],
    },
    { id: "open", name: "Summary" },
    { id: "p", name: "Prices", visibility: "veryHidden" },
  ],
  1904,
  [{ sheetId: "s", row: 1, column: 0, rows: 1, columns: 1, code: "0.0%" }],
);

function transferred() {
  const editor = createWorkbookEditor(source);
  editor.defineTable(0, {
    name: "Counts",
    sheetId: "s",
    row: 0,
    column: 0,
    rows: 2,
    columns: 1,
  });
  return structuredClone({
    ...editor.getWorkbook(),
    revision: 3,
    contentRevision: 1,
    sourceHiddenSheets: { hidden: 1, veryHidden: 1 },
  });
}

it("restores and owns a complete workbook without opening an editing session", () => {
  const input = transferred();
  const expected = createWorkbookEditor(input).getWorkbook();
  const result = restoreWorkbook(input);
  expect(result).toStrictEqual(expected);
  expect(result.sheets.map((s) => s.id)).toEqual(["s", "open", "p"]);
  expect(result.revision).toBe(3);
  expect(result.contentRevision).toBe(1);
  expect(result.tables?.[0].ids).toEqual(["Counts:1:1"]);
  expect(restoreWorkbook(result)).toBe(result);
  expect(restoreWorkbook(source)).toBe(source);
  expect(createWorkbookEditor(result).getWorkbook()).toBe(result);
  expect(Object.isFrozen(result)).toBe(true);
  expect(Object.isFrozen(result.sourceHiddenSheets)).toBe(true);
  expect(Object.isFrozen(result.tables![0].ids)).toBe(true);
  const position = { row: 1, column: 0 };
  const cell = readStoredCell(input.sheets[0], position)!;
  Object.assign(cell, { cached: 42 });
  Object.assign(input.sheets[1], { name: "Changed" });
  Object.assign(input.tables![0].ids, { 0: "changed" });
  input.sourceHiddenSheets.hidden = 0;
  expect(readStoredCell(result.sheets[0], position)).toEqual({
    formula: "2+3",
    cached: 77,
  });
  expect(result.sheets[1].name).toBe("Summary");
  expect(result.sourceHiddenSheets).toEqual({ hidden: 1, veryHidden: 1 });
  expect(result.tables![0].ids).toEqual(["Counts:1:1"]);
});

it("applies the same validation as an editor when restoring a clone", () => {
  const book = transferred();
  const invalid: Workbook[] = [
    { ...book, revision: -1 },
    { ...book, contentRevision: 4 },
    { ...book, sourceHiddenSheets: { hidden: 2, veryHidden: 1 } },
    { ...book, sheets: book.sheets.slice(0, 1) },
    { ...book, sheets: [book.sheets[1], book.sheets[1]] },
    { ...book, tables: [{ ...book.tables![0], ids: ["Counts:9:1"] }] },
    { ...book, formats: [{ ...book.formats![0], sheetId: "missing" }] },
  ];
  for (const input of invalid) {
    expect(() => createWorkbookEditor(input)).toThrow();
    expect(() => restoreWorkbook(input)).toThrow();
  }
});

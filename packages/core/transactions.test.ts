import { it, expect, vi } from "vitest";
import {
  createSpreadsheet,
  createWorkbook,
  readStoredCell,
  parseCellEdit,
} from "./src/index.js";
const workbook = createWorkbook([
  {
    id: "s",
    name: "Sales",
    cells: [
      { row: 0, column: 0, value: 1 },
      { row: 300, column: 0, value: false },
      { row: 0, column: 1, value: { formula: "A1*2", cached: 2 } },
    ],
  },
  { id: "b", name: "Blank" },
]);
const a = { sheetId: "s", row: 0, column: 0, value: 2 };
it("publishes one revision per batch and undo with structural sharing", () => {
  const editor = createSpreadsheet({ workbook });
  const onChange = vi.fn();
  const stop = editor.subscribe(onChange);
  expect(editor.apply(0, [a, { ...a, sheetId: "b", value: "=literal" }])).toBe(
    1,
  );
  const next = editor.getWorkbook();
  expect(next.sheets[0].blocks[1]).toBe(workbook.sheets[0].blocks[1]);
  expect(readStoredCell(next.sheets[0], a)).toBe(2);
  expect(readStoredCell(next.sheets[1], a)).toBe("=literal");
  expect(editor.undo()).toBe(true);
  expect(editor.getWorkbook()).toEqual({ ...workbook, revision: 2 });
  expect(editor.undo()).toBe(false);
  expect(onChange).toHaveBeenCalledTimes(2);
  stop();
  editor.apply(2, [{ ...a, row: 300, value: undefined }]);
  expect(editor.getWorkbook().sheets[0].rows).toBe(1);
  expect(onChange).toHaveBeenCalledTimes(2);
});
it("rejects stale, invalid, duplicate, mistyped and read-only writes atomically", () => {
  const editor = createSpreadsheet({ workbook });
  expect(() => editor.apply(1, [a])).toThrow();
  for (const op of [
    a,
    { ...a, column: 1 },
    { ...a, row: -1 },
    { ...a, sheetId: "missing" },
    { ...a, row: 300, value: "abc" },
  ])
    expect(() => editor.apply(0, [a, op])).toThrow();
  expect(editor.getWorkbook()).toBe(workbook);
  expect(editor.apply(0, [{ ...a, value: 1 }])).toBe(0);
  expect(editor.undo()).toBe(false);
});
it("parses strict typed replacements, clearing and new literal text", () => {
  expect(parseCellEdit(false, "TRUE")).toBe(true);
  expect(parseCellEdit(1, ".4")).toBe(0.4);
  expect(parseCellEdit(1, "-0")).toBe(0);
  expect(parseCellEdit(undefined, "=1")).toBe("=1");
  expect(parseCellEdit(3, "")).toBeUndefined();
  for (const input of ["1,000", "abc", "NaN", "Infinity", "0xff", " "])
    expect(() => parseCellEdit(1, input)).toThrow();
  expect(() => parseCellEdit(false, "0")).toThrow();
  expect(() => parseCellEdit({ error: "#N/A" }, "")).toThrow();
});
it("takes ownership of a structured clone without mutating its rows on undo", () => {
  const copy = structuredClone(workbook);
  const editor = createSpreadsheet({ workbook: copy });
  editor.apply(0, [a]);
  expect(readStoredCell(copy.sheets[0], a)).toBe(1);
  editor.undo();
  expect(readStoredCell(editor.getWorkbook().sheets[0], a)).toBe(1);
  expect(Object.isFrozen(editor.getWorkbook().sheets[0].blocks[0][0])).toBe(
    true,
  );
});
it("never changes history on exhausted revisions", () => {
  const editor = createSpreadsheet({
    workbook: { ...workbook, revision: Number.MAX_SAFE_INTEGER },
  });
  expect(() => editor.apply(Number.MAX_SAFE_INTEGER, [a])).toThrow();
  expect(editor.canUndo()).toBe(false);
  const last = createSpreadsheet({
    workbook: { ...workbook, revision: Number.MAX_SAFE_INTEGER - 1 },
  });
  last.apply(Number.MAX_SAFE_INTEGER - 1, [a]);
  expect(() => last.undo()).toThrow();
  expect(last.canUndo()).toBe(true);
});

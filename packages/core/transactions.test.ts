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
it("replays batches as new revisions and branches only after a real edit", () => {
  const editor = createSpreadsheet({ workbook });
  const notify = vi.fn();
  editor.subscribe(notify);
  editor.apply(0, [
    { ...a, value: undefined },
    { ...a, sheetId: "b", value: "" },
  ]);
  const changed = editor.getWorkbook();
  expect(editor.history()).toEqual({ undo: 1, redo: 0, cells: 2 });
  expect(editor.undo()).toBe(true);
  expect(editor.getWorkbook()).toEqual({ ...workbook, revision: 2 });
  editor.apply(2, [{ ...a, value: 1 }]);
  expect(() => editor.apply(2, [{ ...a, column: 1 }])).toThrow();
  expect(editor.canRedo()).toBe(true);
  expect(editor.redo()).toBe(true);
  expect(editor.getWorkbook()).toEqual({ ...changed, revision: 3 });
  expect(editor.redo()).toBe(false);
  editor.undo();
  editor.apply(4, [a]);
  expect(editor.history()).toEqual({ undo: 1, redo: 0, cells: 1 });
  expect(editor.redo()).toBe(false);
  expect(notify).toHaveBeenCalledTimes(5);
});
it("evicts oldest history, prevents oversized changes and preserves redo at exhaustion", () => {
  const editor = createSpreadsheet({ workbook });
  for (let n = 0; n < 101; n++) editor.apply(n, [{ ...a, value: n + 2 }]);
  expect(editor.history()).toEqual({ undo: 100, redo: 0, cells: 100 });
  for (let n = 0; n < 100; n++) expect(editor.undo()).toBe(true);
  expect(editor.undo()).toBe(false);
  expect(readStoredCell(editor.getWorkbook().sheets[0], a)).toBe(2);
  expect(() => editor.apply(201, Array(100001).fill(a))).toThrow(/100000/);
  const end = Number.MAX_SAFE_INTEGER;
  const last = createSpreadsheet({
    workbook: { ...workbook, revision: end - 2 },
  });
  last.apply(end - 2, [a]);
  last.undo();
  expect(() => last.redo()).toThrow(/exhausted/);
  expect(last.canRedo()).toBe(true);
});
it("checks actual iterations and restores wide sparse rows without empty blocks", () => {
  const editor = createSpreadsheet({ workbook });
  const writes = [a];
  writes[Symbol.iterator] = function* () {
    for (let column = 0; column < 100001; column++)
      yield {
        ...a,
        row: 10 + Math.floor(column / 10000),
        column: column % 10000,
      };
  } as (typeof writes)[typeof Symbol.iterator];
  expect(() => editor.apply(0, writes)).toThrow(/100000/);
  const wide = Array.from({ length: 10000 }, (_, column) => ({
    ...a,
    sheetId: "b",
    column,
  }));
  editor.apply(0, wide);
  editor.undo();
  expect(editor.getWorkbook().sheets[1]).toEqual(workbook.sheets[1]);
});
it("checks stale revisions before reading the layout, format or condition payload", () => {
  const editor = createSpreadsheet({ workbook });
  editor.apply(0, [a]);
  const read = vi.fn(() => {
    throw Error("Read stale metadata");
  });
  const stale = new Proxy([] as never[], { get: read });
  for (const change of [
    editor.applyLayout,
    editor.setConditions,
    editor.applyFormats,
  ]) {
    expect(() => change(0, stale)).toThrow(/stale workbook revision/i);
  }
  expect(read).not.toHaveBeenCalled();
  expect(editor.getChangeRevision()).toBe(1);
});

import { it, expect } from "vitest";
import {
  createWorkbook,
  createSpreadsheet,
  createWorkbookPresenter,
  createDirtyTracker,
  mergeAt,
  columnWidthAt,
} from "./src/index.js";
const a = { row: 0, column: 0, sheetId: "s" },
  b = { ...a, column: 1 };
const merge = { ...a, kind: "merge", rows: 2, columns: 2 } as const,
  width = { kind: "width", sheetId: "s", column: 0, pixels: 208 } as const;
function fixture() {
  return createSpreadsheet({
    workbook: createWorkbook([
      {
        id: "s",
        name: "Sales",
        cells: [
          { ...a, value: "Label" },
          { ...a, column: 2, value: 0 },
        ],
      },
    ]),
  });
}
it("retains sparse merge and width metadata in validated history and dirty checkpoints", () => {
  const e = fixture(),
    d = createDirtyTracker(e);
  e.applyLayout(0, [merge, width]);
  expect(d.getSnapshot()).toMatchObject({
    dirty: true,
    layout: true,
    count: 0,
  });
  const copy = createSpreadsheet({
    workbook: structuredClone(e.getWorkbook()),
  });
  expect(mergeAt(copy.getWorkbook(), b)).toMatchObject({
    row: 0,
    column: 0,
    rows: 2,
    columns: 2,
  });
  expect(columnWidthAt(copy.getWorkbook(), "s", 0)).toBe(208);
  e.undo();
  expect(d.getSnapshot().dirty).toBe(false);
  e.redo();
  const off = e.registerValidator((_, __, ___, next) =>
    next ? [{ field: "layout", code: "locked", message: "locked" }] : [],
  );
  expect(() => e.undo()).toThrow(/locked/);
  off();
  e.applyLayout(3, [{ ...b, kind: "unmerge" }]);
  expect(mergeAt(e.getWorkbook(), a)).toBeUndefined();
  e.apply(4, [{ ...b, value: "editable" }]);
});
it("blocks overlap, data loss, invalid sizes, split formats and covered writes including paste", () => {
  const e = fixture(),
    p = createWorkbookPresenter(e);
  for (const edit of [
    { ...merge, columns: 3 },
    { ...width, pixels: 0 },
    { ...merge, column: 16383 },
  ])
    expect(() => e.applyLayout(0, [width, edit])).toThrow();
  expect(e.getChangeRevision()).toBe(0);
  e.applyLayout(0, [merge]);
  expect(() => e.applyLayout(1, [{ ...merge, row: 1 }])).toThrow();
  expect(() => e.apply(1, [{ ...b, value: 1 }])).toThrow(/merged/);
  expect(() => e.applyFormulas(1, [{ ...b, formula: "1+2" }])).toThrow();
  expect(p.previewPaste("one\ttwo")).toBe(false);
  expect(() =>
    e.applyFormats(1, [{ ...b, code: "0%", rows: 1, columns: 1 }]),
  ).toThrow(/merged/);
  expect(e.getChangeRevision()).toBe(1);
});
it("shifts intact merges and widths but blocks insertion across a merge", () => {
  const e = fixture();
  e.applyLayout(0, [merge, width]);
  const insert = {
    sheetId: "s",
    revision: 1,
    kind: "insert",
    axis: "column",
    before: 1,
  } as const;
  expect(() => e.previewReferences(insert)).toThrow(/merge/);
  e.commitReferences(e.previewReferences({ ...insert, before: 0 }).token);
  expect(mergeAt(e.getWorkbook(), b)?.column).toBe(1);
  expect(columnWidthAt(e.getWorkbook(), "s", 1)).toBe(208);
  e.undo();
  expect(mergeAt(e.getWorkbook(), a)?.column).toBe(0);
  e.redo();
  expect(mergeAt(e.getWorkbook(), a)).toBeUndefined();
});
it("compares restored layout by geometry independent of operation order", () => {
  const e = fixture();
  e.applyLayout(0, [merge, width]);
  const d = createDirtyTracker(e);
  expect(e.applyLayout(1, [{ ...a, kind: "unmerge" }, merge])).toBe(1);
  expect(e.applyLayout(1, [{ ...width, pixels: null }, width])).toBe(1);
  expect(d.getSnapshot().dirty).toBe(false);
});

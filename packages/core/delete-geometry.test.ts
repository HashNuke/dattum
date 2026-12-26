import { it, expect } from "vitest";
import {
  createWorkbook,
  createWorkbookEditor,
  parseAddress,
  appearanceAt,
  numberFormatAt,
  columnWidthAt,
  mergeAt,
  type Workbook,
} from "./src/index.js";
import { deleteGeometry } from "./src/delete-geometry.js";
const at = (name: string, sheetId = "s") => ({
  ...parseAddress(name),
  sheetId,
});
const rows = { axis: "row", start: 1, count: 3, sheetId: "s" } as const;
const cols = { ...rows, axis: "column" } as const;
function fixture() {
  const e = createWorkbookEditor(
    createWorkbook([
      { name: "First", id: "s" },
      { name: "Other", id: "x" },
    ]),
  );
  e.applyFormats(0, [
    { ...at("A1"), rows: 1048576, columns: 1, code: "0.0%" },
    { ...at("A1"), rows: 1, columns: 16384, appearance: { bold: true } },
    { ...at("A1"), rows: 6, columns: 6, appearance: { italic: true } },
    { ...at("A3"), rows: 3, columns: 3, appearance: { color: "#143975" } },
    { ...at("B2"), rows: 3, columns: 1, code: "0.00" },
    { ...at("A1"), rows: 2, columns: 3, code: "0.00" },
    { ...at("E6"), rows: 1, columns: 1, code: "0.0%" },
    { ...at("B4", "x"), rows: 2, columns: 1, code: "0.00" },
  ]);
  e.applyLayout(1, [
    { kind: "merge", ...at("C2"), rows: 2, columns: 2 },
    { kind: "merge", ...at("E5"), rows: 2, columns: 2 },
    { kind: "width", sheetId: "s", column: 1, pixels: 120 },
    { kind: "width", sheetId: "s", column: 4, pixels: 88 },
    { kind: "merge", ...at("C2", "x"), rows: 2, columns: 2 },
  ]);
  return e.getWorkbook();
}
const after = (book: Workbook, r: ReturnType<typeof deleteGeometry>) => ({
  ...book,
  formats: r.formats ?? book.formats,
  layout: r.layout ?? book.layout,
});
it("clips ordered format layers across both edges while preserving full-height defaults", () => {
  const book = fixture();
  const r = deleteGeometry(book, rows, false);
  const next = after(book, r);
  expect(r.summary).toMatchObject({
    removedFormats: 1,
    clippedFormats: 3,
    removedMerges: 1,
    removedWidths: 0,
  });
  expect(appearanceAt(next, at("C2"))?.color).toBe("#143975");
  expect(appearanceAt(next, at("C3"))?.italic).toBe(true);
  expect(appearanceAt(next, at("C4"))?.italic).toBeFalsy();
  expect(numberFormatAt(next, at("A1048576"))).toBe("0.0%");
  expect(numberFormatAt(next, at("A1"))).toBe("0.00");
  expect(numberFormatAt(next, at("E3"))).toBe("0.0%");
  expect(mergeAt(next, at("F3"))).toMatchObject({ row: 1, column: 4 });
  expect(mergeAt(next, at("C2"))).toBeUndefined();
  expect(mergeAt(next, at("C2", "x"))).toBeDefined();
  expect(numberFormatAt(next, at("B5", "x"))).toBe("0.00");
  expect(columnWidthAt(next, "s", 4)).toBe(88);
  expect(Object.isFrozen(r.formats)).toBe(true);
  expect(r.layout?.every(Object.isFrozen)).toBe(true);
  expect(book).toEqual(fixture());
});
it("removes complete merges and widths but moves later layout and keeps whole-row defaults", () => {
  const book = fixture(),
    r = deleteGeometry(book, cols, false),
    next = after(book, r);
  expect(r.summary).toMatchObject({
    removedMerges: 1,
    removedWidths: 1,
    removedFormats: 1,
  });
  expect(columnWidthAt(next, "s", 1)).toBe(88);
  expect(columnWidthAt(next, "s", 4)).toBeUndefined();
  expect(mergeAt(next, at("C6"))).toMatchObject({ row: 4, column: 1 });
  expect(appearanceAt(next, at("XFD1"))?.bold).toBe(true);
  expect(appearanceAt(next, at("A4"))?.color).toBe("#143975");
  expect(appearanceAt(next, at("B4"))?.color).toBeUndefined();
  expect(appearanceAt(next, at("C4"))?.italic).toBe(true);
});
it("blocks partial merges and all restricted metadata mutations", () => {
  const book = fixture();
  for (const request of [rows, cols]) {
    // C2:D3 is two rows high and two columns wide. Cutting either
    // individual row or column would leave half the merge.
    for (const start of request.axis === "row" ? [1, 2] : [2, 3])
      expect(() =>
        deleteGeometry(book, { ...request, start, count: 1 }, false),
      ).toThrow(/merge/i);
    expect(() => deleteGeometry(book, request, true)).toThrow(/protected/i);
    expect(() =>
      deleteGeometry({ ...book, formats: [] }, request, true),
    ).toThrow(/protected/i);
    expect(deleteGeometry(book, { ...request, start: 12 }, true)).toMatchObject(
      { formats: undefined, layout: undefined },
    );
  }
});

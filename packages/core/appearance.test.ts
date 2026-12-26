import { it, expect } from "vitest";
import {
  createSpreadsheet,
  createWorkbook,
  createWorkbookPresenter,
  createDirtyTracker,
  appearanceAt,
  numberFormatAt,
} from "./src/index.js";
const a = { row: 0, column: 0, sheetId: "s" },
  range = { ...a, rows: 100000, columns: 2 };
const style = {
  bold: true,
  color: "#123456",
  fill: "#FAFAFA",
  border: "#C0C0C0",
  align: "center",
  wrap: true,
} as const;
function fixture() {
  return createSpreadsheet({
    workbook: createWorkbook([
      { id: "s", name: "Sales", cells: [{ ...a, value: 0.125 }] },
    ]),
  });
}
it("keeps interned styles independent of numbers and handles overlapping clears", () => {
  const e = fixture(),
    p = createWorkbookPresenter(e),
    d = createDirtyTracker(e);
  e.applyFormats(0, [
    { ...range, code: "0.0%" },
    { ...range, appearance: style },
    { ...range, column: 2, appearance: { ...style } },
  ]);
  const book = e.getWorkbook();
  expect(appearanceAt(book, a)).toEqual(style);
  expect(appearanceAt(book, { ...a, row: 99999, column: 3 })).toBe(
    appearanceAt(book, a),
  );
  expect(Object.isFrozen(appearanceAt(book, a))).toBe(true);
  expect(p.project(1, 1).rows[0].cells[0]).toMatchObject({
    appearance: style,
    text: "12.5%",
  });
  e.applyFormats(1, [{ ...range, rows: 1, columns: 1, appearance: null }]);
  expect(appearanceAt(e.getWorkbook(), a)).toBeUndefined();
  expect(appearanceAt(e.getWorkbook(), { ...a, row: 1 })).toEqual(style);
  expect(numberFormatAt(e.getWorkbook(), a)).toBe("0.0%");
  e.undo();
  e.undo();
  expect(d.getSnapshot().dirty).toBe(false);
  e.redo();
  expect(appearanceAt(e.getWorkbook(), a)).toEqual(style);
});
it("rejects unsafe or ambiguous style input atomically", () => {
  const e = fixture();
  for (const appearance of [
    { bold: 1 },
    { align: "up" },
    { fill: "red" },
    { border: "none" },
    { opacity: 2 },
    { wrap: "true" },
    {},
  ])
    expect(() =>
      e.applyFormats(0, [
        { ...range, appearance: style },
        { ...range, appearance: appearance as typeof style },
      ]),
    ).toThrow();
  expect(() =>
    e.applyFormats(0, [{ ...range, code: "0%", appearance: style } as never]),
  ).toThrow();
  expect(e.getChangeRevision()).toBe(0);
});

import { appearanceAt, type CellAppearance } from "./src/index.js";
import { copySelection } from "./src/index.js";
import { it, expect } from "vitest";
import {
  createWorkbook,
  createSpreadsheet,
  createWorkbookPresenter,
  createDirtyTracker,
  numberFormatAt,
  createCalculation,
} from "./src/index.js";
const cell = { sheetId: "s", row: 0, column: 0 },
  style = { ...cell, rows: 3, columns: 1, code: "0.0%" } as const;
const fixture = () =>
  createSpreadsheet({
    workbook: createWorkbook([
      { id: "s", name: "Sales", cells: [{ ...cell, value: 0.125 }] },
    ]),
  });
it("commits one immutable range including blanks and tracks it independently of data", () => {
  const e = fixture(),
    d = createDirtyTracker(e),
    p = createWorkbookPresenter(e),
    calc = createCalculation(e);
  expect(e.applyFormats(0, [style])).toBe(1);
  expect(p.project(1, 1).rows[0].cells[0].text).toBe("12.5%");
  expect(calc.read(cell)).toBe(0.125);
  expect(d.getSnapshot()).toMatchObject({
    dirty: true,
    formatting: true,
    count: 0,
  });
  expect(numberFormatAt(e.getWorkbook(), { ...cell, row: 2 })).toBe("0.0%");
  expect(Object.isFrozen(e.getWorkbook().formats?.[0])).toBe(true);
  const clone = createSpreadsheet({
    workbook: structuredClone(e.getWorkbook()),
  });
  expect(numberFormatAt(clone.getWorkbook(), cell)).toBe("0.0%");
  expect(e.applyFormats(1, [style])).toBe(1);
  e.undo();
  expect(d.getSnapshot().dirty).toBe(false);
  e.redo();
  const saved = d.checkpoint();
  e.applyFormats(3, [{ ...style, code: "General" }]);
  d.acknowledge(saved);
  expect(d.getSnapshot().dirty).toBe(true);
  e.undo();
  expect(d.getSnapshot().dirty).toBe(false);
});
it("rejects malformed or stale batches atomically and allows JS overrides", () => {
  const e = fixture(),
    p = createWorkbookPresenter(e);
  expect(() =>
    e.applyFormats(0, [style, { ...style, row: 1048575 }]),
  ).toThrow();
  expect(() => e.applyFormats(0, [{ ...style, sheetId: "missing" }])).toThrow();
  expect(() =>
    e.applyFormats(0, [{ ...style, code: "custom" as "0.00" }]),
  ).toThrow();
  expect(e.getChangeRevision()).toBe(0);
  e.applyFormats(0, [style]);
  expect(() => e.applyFormats(0, [style])).toThrow();
  p.formatters.register(cell, () => "local");
  expect(p.project(1, 1).rows[0].cells[0].text).toBe("local");
});
it("inserts through blank styled ranges with atomic history and bounds", () => {
  const e = fixture(),
    insert = {
      sheetId: "s",
      axis: "row",
      before: 2,
      kind: "insert",
      revision: 1,
    } as const;
  e.applyFormats(0, [{ ...style, row: 1 }]);
  e.commitReferences(e.previewReferences(insert).token);
  expect(e.getWorkbook().formats?.[0].rows).toBe(4);
  e.undo();
  expect(e.getWorkbook().formats?.[0].rows).toBe(3);
  e.applyFormats(3, [{ ...style, row: 1048573 }]);
  expect(() => e.previewReferences({ ...insert, revision: 4 })).toThrow();
});
it("copies visible text or raw values separately and suppresses stale numeric caches", () => {
  const e = fixture(),
    p = createWorkbookPresenter(e);
  e.applyFormats(0, [style]);
  expect(copySelection(p).text).toBe("12.5%");
  expect(copySelection(p, { representation: "raw" }).text).toBe("0.125");
  const f = createSpreadsheet({
      workbook: createWorkbook([
        {
          id: "s",
          name: "Sales",
          cells: [{ ...cell, value: { formula: "1/8", cached: 0.125 } }],
        },
      ]),
    }),
    v = createWorkbookPresenter(f);
  f.applyFormats(0, [style]);
  expect(v.project(1, 1).rows[0].cells[0].text).toBe("Stale");
  expect(copySelection(v).text).toBe("Stale");
  v.formatters.register(cell, ({ value }) =>
    value === undefined ? "live" : "stale number",
  );
  expect(copySelection(v).text).toBe("live");
  expect(v.project(1, 1).rows[0].cells[0].text).toBe("live");
});
it("keeps disjoint reapplication clean and uses presenter locale for display and copy", () => {
  const e = fixture(),
    p = createWorkbookPresenter(e),
    a = { ...style, code: "#,##0.00" as const };
  e.applyFormats(0, [a, { ...style, column: 1 }]);
  expect(e.applyFormats(1, [a])).toBe(1);
  p.formatters.configure("de-DE");
  expect(p.project(1, 1).rows[0].cells[0].text).toBe("0,13");
  expect(copySelection(p).text).toBe("0,13");
});
it("checks formatting rules during apply, structural preview and history", () => {
  const e = fixture(),
    lock = () =>
      e.registerValidator((_, __, formats) =>
        formats
          ? [{ field: "formats", code: "locked", message: "locked" }]
          : [],
      );
  const off = lock();
  expect(() => e.applyFormats(0, [style])).toThrow(/locked/);
  off();
  e.applyFormats(0, [style]);
  lock();
  expect(() => e.undo()).toThrow(/locked/);
  expect(() =>
    e.previewReferences({
      kind: "insert",
      axis: "row",
      before: 1,
      sheetId: "s",
      revision: 1,
    }),
  ).toThrow(/locked/);
});
it("validates typefaces and point sizes on write and load, preserving history and number codes", () => {
  const e = fixture();
  const region = { ...cell, rows: 1, columns: 1 };
  const patch = {
    ...region,
    appearance: { fontFamily: "Courier New", fontSize: 14, bold: true },
  } as const;
  expect(e.applyFormats(0, [style, patch])).toBe(1);
  expect(appearanceAt(e.getWorkbook(), cell)).toEqual(patch.appearance);
  expect(numberFormatAt(e.getWorkbook(), cell)).toBe("0.0%");
  e.undo();
  expect(appearanceAt(e.getWorkbook(), cell)).toBeUndefined();
  e.redo();
  const book = e.getWorkbook();
  const loaded = createSpreadsheet({ workbook: structuredClone(book) });
  expect(appearanceAt(loaded.getWorkbook(), cell)).toEqual(patch.appearance);
  for (const bad of [
    { fontSize: 13.5 },
    { fontSize: Infinity },
    { fontSize: "14" },
    { fontSize: 0 },
    { fontFamily: "Arial, fantasy" },
    { fontFamily: '"><script>' },
  ]) {
    const malformed = { ...patch, appearance: bad as CellAppearance };
    expect(() =>
      e.applyFormats(e.getChangeRevision(), [style, malformed]),
    ).toThrow();
    expect(() =>
      createSpreadsheet({ workbook: { ...book, formats: [malformed] } }),
    ).toThrow();
    expect(e.getWorkbook()).toBe(book);
  }
});

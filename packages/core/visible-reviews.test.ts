import { expect, it } from "vitest";
import {
  createAuthoredWorkbook,
  createWorkbook,
  createWorkbookPresenter,
  createWorksheetChanges,
  createDirtyTracker,
  reviewConditionalFormatting,
} from "./src/index.js";
const at = (sheetId: string) => ({ sheetId, row: 0, column: 0 });
function setup() {
  const { editor, entry } = createAuthoredWorkbook({
    source: "new",
    formulas: true,
    workbook: createWorkbook([
      { id: "r", name: "Rates", visibility: "hidden" },
      { id: "o", name: "Orders" },
      { id: "i", name: "Internal", visibility: "veryHidden" },
      { id: "c", name: "Catalog" },
    ]),
  });
  const p = createWorkbookPresenter(editor, { entry });
  return { editor, p };
}

it("keeps total dirty counts, confines details to visible worksheets and accepts one baseline", () => {
  const { editor, p } = setup();
  const tracker = createDirtyTracker(editor);
  const review = createWorksheetChanges(editor, p);
  const changes = ["r", "o", "i"].map((sheetId) => ({
    ...at(sheetId),
    value: sheetId,
  }));
  editor.apply(0, changes);
  expect(tracker.sheetCount("r")).toBe(1);
  expect(tracker.hasCell(at("i"))).toBe(true);
  expect(review.getSnapshot()).toMatchObject({
    count: 3,
    hiddenCells: 2,
    dirty: true,
  });
  for (const id of ["r", "i", "unknown"]) {
    expect(review.sheetCount(id)).toBe(0);
    expect(review.hasCell(at(id))).toBe(false);
    expect(review.list(id)).toEqual([]);
  }
  const [item] = review.list("o");
  expect(item.current).toBe('"o"');
  expect(review.jump({ ...item, sheetId: "i" })).toBe(false);
  expect(review.jump(item)).toBe(true);
  expect(review.accept(review.getSnapshot())).toBe(true);
  expect(review.getSnapshot()).toMatchObject({
    count: 0,
    hiddenCells: 0,
    dirty: false,
  });
  editor.undo();
  expect(review.getSnapshot()).toMatchObject({
    count: 3,
    hiddenCells: 2,
    dirty: true,
  });
  expect(review.jump(item)).toBe(false);
  editor.redo();
  expect(review.getSnapshot().hiddenCells).toBe(0);
  review.dispose();
  tracker.dispose();
});
it("withholds hidden rules without renumbering, editing or deleting them", () => {
  const { editor, p } = setup();
  const rules = ["r", "o", "i", "c"].map((id, i) => ({
    ...at(id),
    rows: 1,
    columns: 1,
    expression: "A1>" + i,
    appearance: { fill: "#ABCDEF" },
  }));
  editor.setConditions(0, rules);
  const originals = editor.getWorkbook().conditions!;
  const review = reviewConditionalFormatting(p);
  expect(review.hiddenRules).toBe(2);
  expect(review.rules.map((item) => [item.sheetName, item.index])).toEqual([
    ["Orders", 1],
    ["Catalog", 3],
  ]);
  const forged = { ...review.rules[0], rule: originals[0], index: 0 };
  expect(() => review.goTo(forged)).toThrow(/review/);
  expect(() => review.remove(forged)).toThrow(/review/);
  expect(p.getSnapshot().sheetId).toBe("o");
  review.remove(review.rules[0]);
  expect(editor.getWorkbook().conditions).toEqual([
    originals[0],
    originals[2],
    originals[3],
  ]);
  editor.undo();
  expect(editor.getWorkbook().conditions).toEqual(originals);
  const fresh = reviewConditionalFormatting(p);
  expect(fresh.goTo(fresh.rules[1])).toBe(true);
  expect(p.getSnapshot().sheetId).toBe("c");
});

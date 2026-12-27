import { expect, it } from "vitest";
import {
  createAuthoredWorkbook,
  createCalculation,
  createWorkbook,
  createDirtyTracker,
  parseAddress,
  address,
} from "./src/index.js";

const formulas = [
  "'Sheet 1'!A1",
  "SUM('Sheet 1'!A1:A5)",
  `INDIRECT("'Sheet 1'!A1")`,
  "A1+B1+C1",
  "SUM('sheet 1'!A:A)",
];
function setup() {
  return createAuthoredWorkbook({
    source: "new",
    formulas: true,
    sheets: true,
    workbook: createWorkbook([
      {
        id: "s",
        name: "Summary",
        cells: formulas.map((formula, column) => ({
          row: 0,
          column,
          value: { formula },
        })),
      },
    ]),
  });
}

it("reconnects missing sheet references, ranges, dynamic targets and downstream consumers", () => {
  const { editor, sheets, entry } = setup();
  const calc = createCalculation(editor);
  const dependency = calc.dependencies();
  function verify(target?: string, expected = 0) {
    const fresh = createCalculation(editor);
    const read = (c: typeof calc) =>
      formulas.map((_, column) => c.read({ row: 0, column, sheetId: "s" }));
    try {
      expect(read(calc)).toEqual(read(fresh));
      if (target) {
        expect(read(calc)).toEqual([
          expected,
          expected,
          expected,
          3 * expected,
          expected,
        ]);
        const query = {
          revision: editor.getChangeRevision(),
          sheetId: target,
          area: "A1",
          limit: 20,
        };
        const owners = dependency
          .dependents(query)
          .matches.map((m) => address(m.owner))
          .sort();
        expect(owners).toEqual(
          fresh
            .dependencies()
            .dependents(query)
            .matches.map((m) => address(m.owner))
            .sort(),
        );
        expect(owners).toEqual(["A1", "B1", "C1", "E1"]);
      } else expect(read(calc)[0]).toEqual({ error: "#REF!" });
    } finally {
      fresh.dispose();
    }
  }
  verify();
  const { sheetId } = sheets.add(0);
  verify(sheetId);
  entry.apply(1, { sheetId, ...parseAddress("A1") }, "7");
  verify(sheetId, 7);
  editor.undo();
  verify(sheetId);
  editor.undo();
  verify();
  editor.redo();
  verify(sheetId);
  editor.redo();
  verify(sheetId, 7);
  editor.undo();
  editor.undo();
  const second = sheets.add(8).sheetId;
  expect(second).not.toBe(sheetId);
  verify(second);
  entry.apply(9, { sheetId: second, ...parseAddress("A1") }, "4");
  verify(second, 4);
  calc.dispose();
});

it("tracks roster changes separately and hides removed coordinates until redo", () => {
  const { editor, sheets, entry } = setup();
  const tracker = createDirtyTracker(editor);
  const saved = tracker.checkpoint();
  const { sheetId } = sheets.add(0);
  expect(tracker.acknowledge(saved)).toBe(true);
  expect(tracker.getSnapshot()).toMatchObject({
    sheets: true,
    count: 0,
    dirty: true,
  });
  editor.undo();
  expect(tracker.getSnapshot()).toMatchObject({
    sheets: false,
    count: 0,
    dirty: false,
  });
  editor.redo();
  const at = { sheetId, row: 3, column: 1 };
  entry.apply(3, at, "5");
  const mark = tracker.checkpoint();
  editor.undo();
  editor.undo();
  expect(tracker.acknowledge(mark)).toBe(true);
  expect(tracker.getSnapshot()).toMatchObject({
    sheets: true,
    count: 0,
    dirty: true,
  });
  expect(tracker.hasRow(at)).toBe(false);
  expect(tracker.hasCell(at)).toBe(false);
  expect(tracker.hasSheet(sheetId)).toBe(false);
  expect(tracker.sheetCount(sheetId)).toBe(0);
  expect(tracker.listSheet(sheetId)).toEqual([]);
  expect(tracker.list()).toEqual([]);
  editor.redo();
  expect(tracker.getSnapshot()).toMatchObject({
    sheets: false,
    count: 1,
    dirty: true,
  });
  expect(tracker.list()).toEqual([at]);
  expect(tracker.listSheet(sheetId)).toEqual([at]);
  editor.redo();
  expect(tracker.getSnapshot()).toMatchObject({
    sheets: false,
    count: 0,
    dirty: false,
  });
  editor.undo();
  editor.undo();
  sheets.add(10);
  expect(tracker.getSnapshot()).toMatchObject({
    sheets: true,
    count: 0,
    dirty: true,
  });
  tracker.dispose();
});

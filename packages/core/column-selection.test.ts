import { expect, it } from "vitest";
import {
  copySelection,
  createAuthoredWorkbook,
  createWorkbook,
  createWorkbookPresenter,
  createWorksheetMenus,
  numberTools,
  numberFormatAt,
  readStoredCell,
} from "./src/index.js";

const at = { sheetId: "s", column: 1, row: 4 };
function setup() {
  const { editor, entry } = createAuthoredWorkbook({
    source: "new",
    workbook: createWorkbook([
      { id: "s", name: "Sales", cells: [{ ...at, value: 0.125 }] },
      { id: "two", name: "Next" },
    ]),
  });
  const p = createWorkbookPresenter(editor, { entry });
  const { group, commands } = numberTools();
  const menu = createWorksheetMenus(p, {}, { ribbon: [group], commands });
  p.select(at);
  return { p, editor, menu };
}
it("selects columns without moving focus to the bottom, and preserves each sheet's selection", () => {
  const { p } = setup();
  expect(p.selectColumn(1)).toBe(true);
  expect(p.getSnapshot()).toMatchObject({
    wholeColumns: true,
    range: { row: 0, column: 1, rows: 1048576, columns: 1 },
    readOnly: true,
    band: { count: 1048576 },
    draft: "",
  });
  const view = p.project(3, 3);
  expect(view.label).toBe("B:B");
  expect(view.origin.row).toBe(2);
  expect(view.rows.map((r) => r.cells[1].edges)).toEqual(["lr", "lr", "lr"]);
  p.move(0, 1, true);
  expect(p.project(4, 4).label).toBe("B:C");
  p.selectColumn(0, true);
  expect(p.project(4, 4).label).toBe("A:B");
  p.activate("two");
  expect(p.getSnapshot().wholeColumns).toBe(false);
  p.activate("s");
  expect(p.project(4, 4).label).toBe("A:B");
  p.cancel();
  expect(p.project(4, 4).label).toBe("B5");
  p.selectColumn(16383);
  p.move(0, 1, true);
  expect(p.project(4, 4).label).toBe("XFD:XFD");
  p.move(1, 0, false);
  expect(p.project(4, 4).label).toBe("XFD6");
  expect(() => p.selectColumn(16384)).toThrow();
  p.selectColumn(1);
  p.extend({ row: 7, column: 1 });
  expect(p.project(4, 4).label).toBe("B6:B8");
});
it("blocks unbounded copy, paste and writes while protecting drafts and paste reviews", () => {
  const { p } = setup();
  p.draft("9");
  expect(p.selectColumn(2)).toBe(false);
  expect(p.getSnapshot().draft).toBe("9");
  p.cancel();
  p.previewPaste("2");
  expect(p.selectColumn(2)).toBe(false);
  expect(p.getSnapshot().mode).toBe("review");
  p.cancel();
  p.selectColumn(2);
  expect(() => copySelection(p)).toThrow(/10,000/);
  p.draft("9");
  expect(p.commit()).toBe(false);
  expect(p.previewPaste("2")).toBe(false);
  expect(p.getSnapshot().error).toMatch(/cell/i);
  p.select({ row: 4, column: 2 });
  expect(p.getSnapshot()).toMatchObject({
    wholeColumns: false,
    error: "",
    readOnly: false,
  });
});
it("keeps a sparse numeric default with single-cell exceptions and new entries", async () => {
  const { editor, p, menu } = setup();
  p.selectColumn(1);
  await menu.run("percent", "ribbon");
  expect(editor.getWorkbook().formats).toHaveLength(1);
  expect(p.project(6, 2).rows[4].cells[1].text).toBe("12.5%");
  p.select(at);
  await menu.run("numberFormat", "ribbon", {
    key: "General",
    snapshot: p.getSnapshot(),
  });
  expect(p.project(6, 2).rows[4].cells[1].text).toBe("0.125");
  p.select({ ...at, row: 1048575 });
  p.draft("10");
  expect(p.commit()).toBe(true);
  expect(
    readStoredCell(editor.getWorkbook().sheets[0], { ...at, row: 1048575 }),
  ).toBe(0.1);
  p.selectColumn(1);
  expect(menu.items("ribbon")[0].current).toBe("mixed");
  await menu.run("numberFormat", "ribbon", {
    key: "General",
    snapshot: p.getSnapshot(),
  });
  expect(numberFormatAt(editor.getWorkbook(), { ...at, row: 1048575 })).toBe(
    "General",
  );
  p.undo();
  expect(menu.items("ribbon")[0].current).toBe("mixed");
  p.undo();
  p.undo();
  expect(numberFormatAt(editor.getWorkbook(), at)).toBe("0.0%");
});
it("refuses partial horizontal merges, including changes by another editor", () => {
  const { editor, p } = setup();
  const merge = { ...at, row: 8, rows: 1, columns: 2, kind: "merge" } as const;
  editor.applyLayout(0, [merge]);
  expect(p.selectColumn(1)).toBe(false);
  expect(p.getSnapshot()).toMatchObject({
    wholeColumns: false,
    error: expect.stringMatching(/merge/i),
  });
  p.selectColumn(0);
  p.selectColumn(2, true);
  expect(p.project(2, 3).label).toBe("A:C");
  p.selectColumn(3);
  editor.applyLayout(1, [{ ...merge, column: 3 }]);
  expect(p.getSnapshot()).toMatchObject({
    wholeColumns: false,
    error: expect.stringMatching(/merge/i),
  });
});
it("avoids fragmenting a full-height style into millions of cells with partial overlays", () => {
  const { editor, p, menu } = setup();
  editor.applyFormats(0, [
    { ...at, rows: 500000, columns: 1, appearance: { bold: true } },
  ]);
  p.selectColumn(1);
  expect(menu.items("ribbon")[0].disabled).toBe(false);
  const home = createWorksheetMenus(
    p,
    {},
    { ribbon: [{ label: "Font", items: ["italic"] }] },
  );
  expect(home.items("ribbon")[0].disabled).toBe(true);
});
it("preserves the moving end of a tall selection on header and Escape", () => {
  const { p } = setup();
  p.extend({ row: 99999, column: 2 });
  const origin = { row: 99995, column: 0 };
  p.selectColumn(2);
  expect(p.project(5, 3, origin).origin.row).toBe(99995);
  p.cancel();
  expect(p.project(5, 3, origin).label).toBe("C100000");
});

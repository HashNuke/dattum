import { expect, it, vi } from "vitest";
import {
  createAuthoredWorkbook,
  createWorkbook,
  createWorkbookPresenter,
  parseAddress,
  projectWorksheet,
  projectWorksheetOrder,
  resolveDestination,
  worksheetTabs,
} from "./src/index.js";

function setup() {
  const { editor, sheets } = createAuthoredWorkbook({
    source: "new",
    sheets: true,
    workbook: createWorkbook([
      { id: "r", name: "Rates", visibility: "hidden" },
      { id: "o", name: "Orders" },
      { id: "i", name: "Q1's costs", visibility: "veryHidden" },
      { id: "c", name: "Catalog" },
      { id: "h", name: " Catalog ", visibility: "hidden" },
    ]),
  });
  return {
    editor,
    sheets,
    p: createWorkbookPresenter(editor),
    other: createWorkbookPresenter(editor),
  };
}

it("starts each presenter on the first visible tab and searches only visible labels", () => {
  const { p, other } = setup();
  expect(p.getSnapshot().sheetId).toBe("o");
  const tabs = worksheetTabs(p.getSnapshot());
  expect(tabs).toEqual([
    { id: "o", label: "Orders", selected: true },
    { id: "c", label: "Catalog", selected: false },
  ]);
  expect(worksheetTabs(p.getSnapshot(), "   cata ")).toEqual([tabs[1]]);
  expect(worksheetTabs(p.getSnapshot(), "rates")).toEqual([]);
  p.activate("c");
  expect(other.getSnapshot().sheetId).toBe("o");
  const before = p.getSnapshot();
  const target = resolveDestination(before, "Orders!C2");
  if (target.kind !== "range") throw Error("Expected an address");
  p.navigate(before, target);
  expect(p.getSnapshot()).toMatchObject({
    sheetId: "o",
    selection: parseAddress("C2"),
    revision: 0,
    canUndo: false,
  });
});

it.each(["r", "i", "h"])(
  "rejects direct, stale and projected hidden targets %s",
  (id) => {
    const { p, editor } = setup();
    p.activate("c");
    p.select(parseAddress("B5"));
    const before = p.getSnapshot();
    const notify = vi.fn();
    p.subscribe(notify);
    const anchor = parseAddress("C2");
    expect(() =>
      p.navigate(before, {
        kind: "range",
        sheetId: id,
        anchor,
        extent: anchor,
      }),
    ).toThrow(/Unknown sheet/);
    expect(() => p.activate(id)).toThrow(/Unknown sheet/);
    expect(() =>
      projectWorksheet(before.book, id, anchor, {
        ...anchor,
        rows: 1,
        columns: 1,
      }),
    ).toThrow(/Unknown worksheet/);
    expect(() =>
      resolveDestination({ book: before.book, sheetId: id }, "A1"),
    ).toThrow(/sheet/);
    expect(p.getSnapshot()).toBe(before);
    expect(editor.getChangeRevision()).toBe(0);
    expect(notify).not.toHaveBeenCalled();
  },
);

it.each(["Rates!A1", "'rATes'!$C$2:A1", "'Q1''s costs'!C2", "' Catalog '!B1"])(
  "rejects hidden address %s without changing a selection",
  (text) => {
    const { p } = setup();
    p.activate("c");
    const before = p.getSnapshot();
    expect(() => resolveDestination(before, text)).toThrow(/sheet/i);
    expect(p.getSnapshot()).toBe(before);
  },
);

it.each(["draft", "paste"])(
  "does not cancel a %s on a rejected activation",
  (mode) => {
    const { p } = setup();
    p.activate("o");
    if (mode === "draft") p.draft("Unfinished");
    else expect(p.previewPaste("2\t6")).toBe(true);
    const before = p.getSnapshot();
    expect(() => p.activate("r")).toThrow(/Unknown sheet/);
    expect(() => p.activate("i")).toThrow(/Unknown sheet/);
    expect(p.getSnapshot()).toBe(before);
  },
);
it("restores the nearest preceding visible tab and its independent selection in each session", () => {
  const { p, other, sheets } = setup();
  const { sheetId } = sheets.add(0);
  for (const [view, at] of [
    [p, "C3"],
    [other, "A4"],
  ] as const) {
    view.activate("c");
    view.select(parseAddress(at));
    view.activate(sheetId);
  }
  p.undo();
  expect(p.getSnapshot()).toMatchObject({
    sheetId: "c",
    selection: parseAddress("C3"),
  });
  expect(other.getSnapshot()).toMatchObject({
    sheetId: "c",
    selection: parseAddress("A4"),
  });
  p.redo();
  expect(p.getSnapshot().sheetId).toBe(sheetId);
  expect(other.getSnapshot().sheetId).toBe("c");
});
it.each(["r", "missing"])(
  "refuses an unavailable sheet before inspecting its merged cells for sorting (%s)",
  (sheetId) => {
    const { p } = setup();
    const state = p.getSnapshot();
    const region = { row: 0, column: 0, rows: 2, columns: 2 };
    const book = {
      ...state.book,
      layout: [{ kind: "merge" as const, sheetId: "r", ...region }],
    };
    expect(() =>
      projectWorksheetOrder(
        { ...state, book, sheetId },
        { ...region, header: false },
        { column: 0, descending: false },
      ),
    ).toThrow("Unknown worksheet");
  },
);

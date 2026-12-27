import { expect, it } from "vitest";
import {
  createCalculation,
  createWorkbook,
  createWorkbookEditor,
  createWorkbookPresenter,
  createAuthoredWorkbook,
  resolveDestination,
  selectionAddress,
  parseAddress,
} from "./src/index.js";

function fixture() {
  const initial = createWorkbook([
    { id: "a", name: "Alpha" },
    {
      id: "b",
      name: "Q1 Sales",
      cells: [{ ...parseAddress("A1"), value: { formula: "1+2", cached: 3 } }],
    },
  ]);
  const editor = createWorkbookEditor(initial);
  const p = createWorkbookPresenter(editor);
  const range = (text: string) => {
    const target = resolveDestination(p.getSnapshot(), text);
    if (target.kind === "unknown") throw Error("Unknown name");
    return target;
  };
  return { editor, p, initial, range };
}

it("lands in one notification across sheets and restores each selection independently", () => {
  const { editor, p, range } = fixture();
  const other = createWorkbookPresenter(editor);
  p.selectColumn(3);
  const old = p.getSnapshot();
  expect(selectionAddress(old)).toBe("D:D");
  const seen: (typeof old)[] = [];
  const stop = p.subscribe(() => seen.push(p.getSnapshot()));
  const landed = p.navigate(old, range("'q1 Sales'!$Z$1000:A$1"));
  expect(landed).toBe(p.getSnapshot());
  expect(seen).toEqual([landed]);
  expect(landed).toMatchObject({
    sheetId: "b",
    selection: parseAddress("Z1000"),
    extent: parseAddress("A1"),
    wholeColumns: false,
    wholeRows: false,
    revision: 0,
  });
  expect(selectionAddress(landed!)).toBe("A1:Z1000");
  expect(p.project(5, 5).label).toBe(selectionAddress(landed!));
  expect(other.getSnapshot().sheetId).toBe("a");
  expect(editor.history()).toEqual({ undo: 0, redo: 0, cells: 0 });
  stop();
  p.activate("a");
  expect(selectionAddress(p.getSnapshot())).toBe("D:D");
  p.activate("b");
  expect(selectionAddress(p.getSnapshot())).toBe("A1:Z1000");
  p.navigate(p.getSnapshot(), range("A1"));
  expect(p.getSnapshot().readOnly).toBe(true);
  p.dispose();
  other.dispose();
});

it("uses the merged selection bounds in both directions and clears a previous band", () => {
  const { p, range, editor } = fixture();
  editor.applyLayout(0, [
    { sheetId: "a", kind: "merge", ...parseAddress("B2"), rows: 2, columns: 2 },
  ]);
  p.selectRow(8);
  p.selectRow(10, true);
  expect(selectionAddress(p.getSnapshot())).toBe("9:11");
  for (const [text, label] of [
    ["C3", "B2:C3"],
    ["C3:A1", "A1:C3"],
    ["A1:C3", "A1:C3"],
  ]) {
    const landed = p.navigate(p.getSnapshot(), range(text))!;
    expect(landed.wholeRows).toBe(false);
    expect(selectionAddress(landed)).toBe(label);
    expect(p.project(5, 5).label).toBe(label);
  }
  expect(p.getSnapshot().extent).toEqual(parseAddress("B2"));
  expect(editor.history().undo).toBe(1);
  p.dispose();
});

it("validates the full destination, snapshot and active mode before changing anything", () => {
  const { p, range } = fixture();
  const start = p.getSnapshot();
  const to = range("'Q1 Sales'!C3:D4");
  const unchanged = () => expect(p.getSnapshot()).toBe(start);
  for (const target of [
    { ...to, sheetId: "absent" },
    { ...to, extent: { row: 1048576, column: 0 } },
    { ...to, anchor: { row: 0, column: -1 } },
  ]) {
    expect(() => p.navigate(start, target)).toThrow();
    unchanged();
  }
  p.select(parseAddress("D4"));
  const newer = p.getSnapshot();
  expect(() => p.navigate(start, to)).toThrow();
  expect(p.getSnapshot()).toBe(newer);
  p.draft("pending");
  const edit = p.getSnapshot();
  expect(() => p.navigate(edit, to)).toThrow();
  expect(p.getSnapshot()).toBe(edit);
  p.cancel();
  expect(p.previewPaste("X\tY")).toBe(true);
  const review = p.getSnapshot();
  expect(() => p.navigate(review, to)).toThrow();
  expect(p.getSnapshot()).toBe(review);
  p.dispose();
  expect(() => p.navigate(review, to)).toThrow();
});

it("refuses a stale snapshot during change delivery before the view refreshes", () => {
  const { p, editor, range } = fixture();
  const original = p.getSnapshot();
  const to = range("'Q1 Sales'!B4");
  let attempt: unknown;
  const unsubscribe = editor.subscribeChanges(() => {
    try {
      p.navigate(original, to);
    } catch (e) {
      attempt = e;
    }
  });
  editor.apply(0, [{ sheetId: "a", row: 0, column: 0, value: 1 }]);
  expect(attempt).toBeInstanceOf(Error);
  expect(p.getSnapshot().sheetId).toBe("a");
  expect(selectionAddress(p.getSnapshot())).toBe("A1");
  unsubscribe();
  p.dispose();
});

it("never overwrites a newer edit during input reads or a subscriber's selection", () => {
  const { p, range } = fixture();
  const to = range("'Q1 Sales'!B3");
  expect(() =>
    p.navigate(p.getSnapshot(), {
      ...to,
      get extent() {
        p.draft("keep");
        return to.extent;
      },
    }),
  ).toThrow();
  expect(p.getSnapshot()).toMatchObject({
    sheetId: "a",
    draft: "keep",
    mode: "edit",
  });
  p.cancel();
  const stop = p.subscribe(() => {
    stop();
    p.select(parseAddress("C5"));
  });
  expect(p.navigate(p.getSnapshot(), to)).toBeUndefined();
  expect(p.getSnapshot()).toMatchObject({
    sheetId: "b",
    selection: parseAddress("C5"),
  });
  const close = p.subscribe(() => {
    close();
    p.dispose();
  });
  expect(p.navigate(p.getSnapshot(), to)).toBeUndefined();
});

it("rejects a resolved target after undo removes its sheet", () => {
  const { initial, p: unused } = fixture();
  unused.dispose();
  const { editor, sheets } = createAuthoredWorkbook({
    workbook: initial,
    source: "new",
    sheets: true,
  });
  const p = createWorkbookPresenter(editor);
  sheets.add(0);
  const target = resolveDestination(p.getSnapshot(), "'Sheet 1'!Z9");
  if (target.kind !== "range") throw Error("Expected range");
  editor.undo();
  const before = p.getSnapshot();
  expect(() => p.navigate(before, target)).toThrow();
  expect(p.getSnapshot()).toBe(before);
  expect(editor.canRedo()).toBe(true);
  p.dispose();
});

it("retains a draft when a user reselects a single cell reached by address", () => {
  const { p, range } = fixture();
  const b2 = parseAddress("B2");
  p.navigate(p.getSnapshot(), range("B2"));
  p.draft("new");
  p.select(b2);
  expect(p.getSnapshot()).toMatchObject({ mode: "edit", draft: "new" });
  p.dispose();
});

it.each(["B2:C3", "C3:B2"])(
  "keeps a draft at a collapsed merged target %s",
  (text) => {
    const { p, editor, range } = fixture();
    editor.applyLayout(0, [
      {
        sheetId: "a",
        kind: "merge",
        ...parseAddress("B2"),
        rows: 2,
        columns: 2,
      },
    ]);
    p.navigate(p.getSnapshot(), range(text));
    p.draft("pending");
    p.select(parseAddress("B2"));
    expect(p.getSnapshot()).toMatchObject({ mode: "edit", draft: "pending" });
    p.dispose();
  },
);

it("projects one consistent sheet when a calculation navigates during a read", () => {
  const { editor, p: unused } = fixture();
  unused.dispose();
  let visited = false;
  const p = createWorkbookPresenter(editor, {
    calculate(editor) {
      const calculation = createCalculation(editor);
      return {
        ...calculation,
        read(at) {
          if (!visited) {
            visited = true;
            const before = p.getSnapshot();
            const to = resolveDestination(before, "Alpha!B2");
            if (to.kind === "range") p.navigate(before, to);
          }
          return calculation.read(at);
        },
      };
    },
  });
  p.activate("b");
  const frame = p.project(5, 5);
  expect(p.getSnapshot().sheetId).toBe("a");
  expect(frame.name).toBe("Q1 Sales");
  expect(frame.label).toBe("A1");
  expect(frame.rows[0].cells[0]).toMatchObject({
    active: true,
    selected: true,
  });
  p.dispose();
});

it.each([
  ["B2:D4", "Z1000"],
  ["D4:B2", "Z1000"],
  ["L91:N93", "A1"],
  ["N93:L91", "A1"],
])(
  "mounts both ends of a range that fits while jumping to %s from %s",
  (text, from) => {
    const { p, range } = fixture();
    const destination = range(text);
    p.navigate(p.getSnapshot(), destination);
    const view = p.project(5, 5, parseAddress(from));
    expect(
      view.rows.flatMap((row) => row.cells).filter((cell) => cell.selected),
    ).toHaveLength(9);
    const active = view.rows
      .flatMap((row) => row.cells)
      .find((cell) => cell.active);
    expect(active).toMatchObject(destination.extent);
    p.dispose();
  },
);

it.each(["A1:Z1000", "Z1000:A1", "XFD1048576:A1", "A1:XFD1048576"])(
  "keeps the moving end of an oversized range mounted for %s",
  (text) => {
    const { p, range } = fixture();
    const destination = range(text);
    p.navigate(p.getSnapshot(), destination);
    const view = p.project(5, 5, parseAddress("G8"));
    expect(
      view.rows.flatMap((row) => row.cells).find((cell) => cell.active),
    ).toMatchObject(destination.extent);
    p.dispose();
  },
);

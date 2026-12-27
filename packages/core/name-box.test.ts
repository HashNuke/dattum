import { expect, it, vi } from "vitest";
import {
  createAuthoredWorkbook,
  createNameBox,
  createWorkbook,
  createWorkbookEditor,
  createWorkbookPresenter,
  parseAddress,
} from "./src/index.js";

function fixture() {
  const editor = createWorkbookEditor(
    createWorkbook([
      { id: "a", name: "Sales" },
      {
        id: "b",
        name: "Sam's Q1",
        cells: [
          { ...parseAddress("B5"), value: { formula: "1+2", cached: 3 } },
        ],
      },
    ]),
  );
  const p = createWorkbookPresenter(editor);
  const box = createNameBox(p);
  return { p, box, editor };
}

it("keeps a private address draft over a passive edit, then resolves against that revision", () => {
  const { p, box, editor } = fixture();
  const elsewhere = createNameBox(p);
  const before = vi.fn();
  expect(box.read()).toMatchObject({ text: "A1", disabled: false, error: "" });
  box.input("'Sam''s Q1'!$B5:A2");
  editor.apply(0, [{ sheetId: "a", row: 1, column: 1, value: "here" }]);
  expect(box.read().text).toBe("'Sam''s Q1'!$B5:A2");
  expect(elsewhere.read().text).toBe("A1");
  const landed = box.submit(before);
  expect(before).toHaveBeenCalledExactlyOnceWith("a");
  expect(landed).toBe(p.getSnapshot());
  expect(landed).toMatchObject({
    revision: 1,
    readOnly: true,
    selection: parseAddress("B5"),
    extent: parseAddress("A2"),
  });
  expect(box.read().text).toBe("A2:B5");
  expect(elsewhere.read().text).toBe("A2:B5");
  expect(editor.history().undo).toBe(1);
  elsewhere.dispose();
  box.dispose();
  p.dispose();
});

it("leaves a whole band and a reversed range alone on unchanged Enter, even after errors", () => {
  const { p, box } = fixture();
  p.selectRow(4);
  p.selectRow(1, true);
  const band = p.getSnapshot();
  expect(box.read().text).toBe("2:5");
  expect(box.submit()).toBe(band);
  box.input("A:A");
  expect(box.submit()).toBeUndefined();
  expect(box.read().error).toMatch(/rows or columns/);
  expect(p.getSnapshot()).toBe(band);
  box.cancel();
  expect(box.read()).toMatchObject({ text: "2:5", error: "" });
  box.input("Z8:B2");
  box.submit();
  const reversed = p.getSnapshot();
  expect(box.read().text).toBe("B2:Z8");
  box.input("B2:Z8");
  expect(box.submit()).toBe(reversed);
  expect(p.getSnapshot().selection).toEqual(parseAddress("Z8"));
  box.dispose();
  p.dispose();
});

it.each(["", "XFE1", "=A1", "Missing!F2", "[book]Sales!A2", "UnknownName"])(
  "keeps invalid %j editable and accepts a correction",
  (text) => {
    const { p, box, editor } = fixture();
    const before = p.getSnapshot();
    box.input(text);
    expect(box.submit()).toBeUndefined();
    expect(box.read()).toMatchObject({ text, error: expect.any(String) });
    expect(box.read().error).not.toBe("");
    expect(p.getSnapshot()).toBe(before);
    expect(editor.history().undo).toBe(0);
    box.input("XFD1048576");
    expect(box.read().error).toBe("");
    expect(box.submit()).toMatchObject({
      selection: parseAddress("XFD1048576"),
    });
    box.dispose();
    p.dispose();
  },
);

it("forgets the input immediately on a new sheet, selection, band, merge or cell draft", () => {
  const { p, box, editor } = fixture();
  box.input("D4");
  p.activate("b");
  p.activate("a");
  expect(box.read().text).toBe("A1");
  box.input("D4");
  p.select(parseAddress("A2"));
  p.select(parseAddress("A1"));
  expect(box.read().text).toBe("A1");
  box.input("D4");
  p.selectColumn(0);
  expect(box.read().text).toBe("A:A");
  p.cancel();
  box.input("D4");
  editor.applyLayout(0, [
    { sheetId: "a", row: 0, column: 0, kind: "merge", columns: 2, rows: 1 },
  ]);
  expect(box.read().text).toBe("A1:B1");
  box.input("D4");
  p.draft("pending");
  expect(box.read()).toMatchObject({ disabled: true, text: "A1:B1" });
  box.input("Z1000");
  expect(box.submit()).toBeUndefined();
  expect(p.getSnapshot().draft).toBe("pending");
  p.cancel();
  editor.undo();
  expect(p.previewPaste("X\tY")).toBe(true);
  box.input("Z1000");
  expect(box.submit()).toBeUndefined();
  expect(p.getSnapshot().mode).toBe("review");
  p.cancel();
  expect(box.read()).toMatchObject({ text: "A1", disabled: false });
  box.dispose();
  p.dispose();
});

it("won't redirect after disposal, a different selection or an edit initiated by a subscriber", () => {
  const { p, box } = fixture();
  box.input("'Sam''s Q1'!B2");
  expect(box.submit(() => p.select(parseAddress("A5")))).toBeUndefined();
  expect(box.read()).toMatchObject({ text: "A5", error: "" });
  const stop = p.subscribe(() => {
    stop();
    p.draft("keep");
  });
  box.input("C1");
  expect(box.submit()).toBeUndefined();
  expect(p.getSnapshot()).toMatchObject({
    mode: "edit",
    draft: "keep",
    selection: parseAddress("C1"),
  });
  p.cancel();
  box.input("'Sam''s Q1'!B3");
  expect(box.submit(() => box.dispose())).toBeUndefined();
  expect(p.getSnapshot().sheetId).toBe("a");
  box.dispose();
  box.input("C5");
  expect(box.submit()).toBeUndefined();
  expect(box.read().disabled).toBe(true);
  p.dispose();
});

it("honors replacement input and failed host handoffs before crossing sheets", () => {
  const { p, box } = fixture();
  const destination = "'Sam''s Q1'!C3";
  box.input(destination);
  expect(box.submit(() => box.input("B3"))).toBeUndefined();
  expect(box.read().text).toBe("B3");
  box.input(destination);
  expect(
    box.submit(() => {
      throw Error("Scroll state unavailable");
    }),
  ).toBeUndefined();
  expect(box.read()).toMatchObject({
    text: destination,
    error: "Scroll state unavailable",
  });
  expect(p.getSnapshot().sheetId).toBe("a");
  p.dispose();
  expect(box.read().disabled).toBe(true);
  expect(box.submit()).toBeUndefined();
  box.dispose();
});

it("preflights the live workbook before returning a selection or saving a viewport", () => {
  const { p, box, editor } = fixture();
  const hook = vi.fn();
  const results: unknown[] = [];
  const stop = editor.subscribeChanges(() => {
    results.push(box.submit());
    box.input("'Sam''s Q1'!C3");
    results.push(box.submit(hook));
  });
  editor.apply(0, [{ sheetId: "b", row: 0, column: 0, value: 1 }]);
  expect(results).toEqual([undefined, undefined]);
  expect(hook).not.toHaveBeenCalled();
  expect(box.submit(hook)).toBe(p.getSnapshot());
  expect(hook).toHaveBeenCalledTimes(1);
  stop();
  box.dispose();
  p.dispose();
});

it.each(["cell", "sheet", "draft", "band"])(
  "cancels the old draft before a reentrant %s round trip",
  (kind) => {
    const { p, box: early } = fixture();
    const stop = p.subscribe(() => {
      stop();
      if (kind === "sheet") p.activate("a");
      else if (kind === "draft" || kind === "band") p.cancel();
      else p.select(parseAddress("A1"));
    });
    const late = createNameBox(p);
    early.input("D4");
    late.input("C4");
    if (kind === "sheet") p.activate("b");
    else if (kind === "draft") p.draft("pending");
    else if (kind === "band") p.selectColumn(0);
    else p.select(parseAddress("A2"));
    expect(early.read().text).toBe("A1");
    expect(late.read().text).toBe("A1");
    expect(late.submit()).toBe(p.getSnapshot());
    expect(p.getSnapshot().selection).toEqual(parseAddress("A1"));
    early.dispose();
    late.dispose();
    p.dispose();
  },
);

it("retires a draft when undo removes its sheet even if observers immediately restore it", () => {
  const { editor, sheets } = createAuthoredWorkbook({
    source: "new",
    workbook: createWorkbook([{ name: "Sales", id: "a" }]),
    sheets: true,
  });
  const { sheetId } = sheets.add(0);
  const resume = editor.subscribe(() => {
    if (editor.getChangeRevision() === 3) p.activate(sheetId);
  });
  const p = createWorkbookPresenter(editor);
  p.activate(sheetId);
  const box = createNameBox(p);
  box.input("D4");
  const restore = editor.subscribeChanges((change) => {
    if (change.sheet?.action === "remove") editor.redo();
  });
  editor.undo();
  expect(p.getSnapshot()).toMatchObject({ sheetId, revision: 3 });
  expect(box.read().text).toBe("A1");
  box.dispose();
  p.dispose();
  resume();
  restore();
});

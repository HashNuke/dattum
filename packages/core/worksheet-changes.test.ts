import { expect, it, vi } from "vitest";
import {
  createAuthoredWorkbook,
  createWorkbook,
  createWorkbookEditor,
  createWorkbookPresenter,
  createWorksheetChanges,
  registerCopyPolicy,
} from "./src/index.js";

const a = { sheetId: "s", row: 0, column: 0 };
const b = { sheetId: "i", row: 49999, column: 25 };

function sample() {
  const { editor, entry } = createAuthoredWorkbook({
    source: "new",
    formulas: true,
    workbook: createWorkbook([
      {
        id: "s",
        name: "Sales",
        cells: [
          { ...a, value: 2 },
          { ...a, column: 1, value: { formula: "A1*2" } },
        ],
      },
      { id: "i", name: "Inventory" },
    ]),
  });
  const p = createWorkbookPresenter(editor, { entry });
  const changes = createWorksheetChanges(editor, p);
  return { editor, p, changes };
}
it("reviews net values by sheet, independent of calculations, drafts and re-entering the same value", () => {
  const { editor, p, changes: c } = sample();
  const events = vi.fn();
  c.subscribe(events);
  const initial = c.getSnapshot();
  p.draft("9");
  expect(c.getSnapshot()).toBe(initial);
  p.cancel();
  editor.apply(0, [{ ...a, value: 2 }]);
  expect(events).not.toHaveBeenCalled();
  editor.apply(0, [
    { ...a, value: 3 },
    { ...b, value: false },
  ]);
  expect(c.getSnapshot()).toMatchObject({
    revision: 1,
    count: 2,
    marked: false,
    dirty: true,
  });
  expect(events).toHaveBeenCalledTimes(1);
  expect(c.list("s")).toEqual([
    expect.objectContaining({ address: "A1", previous: "2", current: "3" }),
  ]);
  const [detail] = c.list("i");
  expect(detail).toMatchObject({
    address: "Z50000",
    previous: "Blank",
    current: "FALSE",
  });
  expect(Object.isFrozen(detail)).toBe(true);
  expect(c.jump({ ...detail })).toBe(false);
  expect(c.jump(detail)).toBe(true);
  expect(p.getSnapshot()).toMatchObject({
    sheetId: "i",
    selection: { row: 49999, column: 25 },
  });
  c.setMarked(true);
  expect(c.getSnapshot().marked).toBe(true);
  expect(c.hasCell(b)).toBe(true);
  expect(c.sheetCount("s")).toBe(1);
  editor.undo();
  expect(c.getSnapshot()).toMatchObject({
    count: 0,
    marked: true,
    dirty: false,
  });
  expect(c.jump(detail)).toBe(false);
  editor.redo();
  expect(c.jump(detail)).toBe(false);
  expect(c.list("i")).toHaveLength(1);
});

it("publishes an atomic new baseline, then tracks undo and redo against the accepted values", () => {
  const { editor, changes: c, p } = sample();
  editor.apply(0, [{ ...a, value: 3 }]);
  const first = c.getSnapshot();
  editor.apply(1, [{ ...a, value: 4 }]);
  expect(c.accept(first)).toBe(false);
  const observed: unknown[] = [];
  c.subscribe(() =>
    observed.push([
      c.getSnapshot().count,
      c.list("s").map((x) => [x.previous, x.current]),
    ]),
  );
  const second = c.getSnapshot();
  expect(c.accept(second)).toBe(true);
  expect(c.accept(second)).toBe(false);
  expect(p.getSnapshot().revision).toBe(2);
  editor.undo();
  editor.redo();
  expect(observed).toEqual([
    [0, []],
    [1, [["4", "3"]]],
    [0, []],
  ]);
});
it("blocks cross-document, edit, paste, stale and reentrant actions and detaches on close", () => {
  const { changes: c, p, editor } = sample();
  const other = sample();
  expect(() => createWorksheetChanges(other.editor, p)).toThrow();
  editor.apply(0, [{ ...b, value: "hi" }]);
  const [entry] = c.list("i"),
    snap = c.getSnapshot();
  expect(other.changes.jump(entry)).toBe(false);
  expect(other.changes.accept(snap)).toBe(false);
  p.draft("keep");
  expect(c.jump(entry)).toBe(false);
  expect(c.accept(snap)).toBe(false);
  expect(p.getSnapshot().draft).toBe("keep");
  p.cancel();
  p.select({ row: 1, column: 0 });
  expect(p.previewPaste("one\ttwo")).toBe(true);
  expect(c.jump(entry)).toBe(false);
  expect(c.accept(snap)).toBe(false);
  expect(p.getSnapshot().mode).toBe("review");
  p.cancel();
  const stop = p.subscribe(() => {
    stop();
    p.draft("other");
  });
  expect(c.jump(entry)).toBe(false);
  expect(p.getSnapshot()).toMatchObject({ mode: "edit", draft: "other" });
  c.dispose();
  c.dispose();
  expect(c.accept(snap)).toBe(false);
  expect(c.jump(entry)).toBe(false);
  expect(c.list("s")).toEqual([]);
  expect(c.sheetCount("i")).toBe(0);
  expect(() => c.subscribe(() => {})).toThrow();
});
it("limits per-sheet details and bounds long literals, even when a different worksheet changes first", () => {
  const { editor, changes: c } = sample();
  editor.apply(0, [
    ...Array.from({ length: 101 }, (_, row) => ({ ...a, row, value: 10 })),
    { ...b, value: "x".repeat(1000) },
  ]);
  expect(c.list("s")).toHaveLength(100);
  expect(c.sheetCount("s")).toBe(101);
  expect(c.list("i")[0].current.length).toBeLessThan(160);
  expect(() => c.list("s", 101)).toThrow();
  expect(c.list("s", 0)).toEqual([]);
  expect(c.list("missing")).toEqual([]);
});
it("requires both trusted entry and authorization before revealing a formula, including a previous one", () => {
  const { editor, p, changes: c } = sample();
  p.select({ row: 0, column: 1 });
  p.draft("4");
  p.commit();
  expect(c.list("s")[0].previous).toBe("Protected formula");
  const release = registerCopyPolicy(p, () => true);
  expect(c.list("s")[0].previous).toBe("=A1*2");
  const deny = registerCopyPolicy(p, (t) => !t.formulas);
  expect(c.list("s")[0].previous).toBe("Protected formula");
  deny();
  release();
  editor.undo();
  p.select({ row: 0, column: 1 });
  p.draft("=A1*4", "formula");
  p.commit();
  expect(JSON.stringify(c.list("s"))).not.toContain("A1*");
});
it("keeps imported source private, distinguishes cached values and respects raw policy", () => {
  const editor = createWorkbookEditor(
    createWorkbook([
      {
        id: "s",
        name: "Orders",
        cells: [{ ...a, value: { formula: "SECRET", cached: 5 } }],
      },
    ]),
  );
  const p = createWorkbookPresenter(editor);
  const c = createWorksheetChanges(editor, p);
  registerCopyPolicy(p, () => true);
  editor.applyFormulas(0, [{ ...a, formula: undefined }]);
  editor.apply(1, [{ ...a, value: "" }]);
  expect(c.list("s")[0]).toMatchObject({
    previous: "Protected formula (cached 5, possibly stale)",
    current: '""',
  });
  registerCopyPolicy(p, () => {
    throw Error("SECRET");
  });
  expect(c.list("s")[0]).toMatchObject({
    previous: "Protected",
    current: "Protected",
  });
});
it("reports format-only changes and accepts them without fabricating cell markers", () => {
  const { editor, changes: c } = sample();
  editor.applyFormats(0, [{ ...a, rows: 1048576, columns: 1, code: "0.0%" }]);
  expect(c.getSnapshot()).toMatchObject({
    dirty: true,
    count: 0,
    formatting: true,
  });
  expect(c.accept(c.getSnapshot())).toBe(true);
  expect(c.getSnapshot().dirty).toBe(false);
  editor.undo();
  expect(c.getSnapshot().formatting).toBe(true);
});
it("navigates to the anchor of a changed cell subsequently covered by a merge", () => {
  const { editor, p, changes: c } = sample();
  const cell = { ...a, row: 3, column: 2 };
  editor.apply(0, [{ ...cell, value: 1 }]);
  c.accept(c.getSnapshot());
  editor.apply(1, [{ ...cell, value: undefined }]);
  editor.applyLayout(2, [
    { ...cell, kind: "merge", column: 1, rows: 1, columns: 2 },
  ]);
  const [detail] = c.list("s");
  expect(detail.address).toBe("C4");
  expect(c.jump(detail)).toBe(true);
  expect(p.getSnapshot().selection).toEqual({ row: 3, column: 1 });
  expect(c.getSnapshot()).toMatchObject({ layout: true, count: 1 });
});
it("never publishes a stale review when a feed observer writes again before presenter refresh", () => {
  const { editor, changes: c } = sample();
  const seen: unknown[] = [];
  c.subscribe(() =>
    seen.push([c.getSnapshot().revision, c.list("s").map((x) => x.current)]),
  );
  editor.subscribeChanges(({ revision }) => {
    if (revision === 1) editor.apply(1, [{ ...a, value: 17 }]);
  });
  editor.apply(0, [{ ...a, value: 9 }]);
  expect(seen).toEqual([[2, ["17"]]]);
});
it("leaves a host's newer selection alone during a cross-sheet jump", () => {
  const { p, editor, changes: c } = sample();
  editor.apply(0, [{ ...b, value: "hi" }]);
  const stop = p.subscribe(() => {
    stop();
    p.select({ row: 2, column: 3 });
  });
  expect(c.jump(c.list("i")[0])).toBe(false);
  expect(p.getSnapshot().selection).toEqual({ row: 2, column: 3 });
});
it("abandons superseded deliveries and keeps feed counts, details and markers in sync", () => {
  const { editor, p, changes: c } = sample();
  const events: unknown[] = [],
    feed: unknown[] = [];
  editor.subscribeChanges(({ revision }) => {
    if (revision === 1) {
      feed.push([
        c.getSnapshot().count,
        c.sheetCount("s"),
        c.hasCell(a),
        c.list("s")[0]?.current,
      ]);
      editor.apply(1, [{ ...a, value: 17 }]);
    }
  });
  c.subscribe(() => {
    if (c.getSnapshot().revision === 2) editor.apply(2, [{ ...a, value: 21 }]);
  });
  c.subscribe(() =>
    events.push([
      c.getSnapshot().revision,
      p.getSnapshot().revision,
      c.list("s")[0]?.current,
    ]),
  );
  editor.apply(0, [{ ...a, value: 10 }]);
  expect(events).toEqual([[3, 3, "21"]]);
  expect(feed).toEqual([[1, 1, true, "Protected"]]);
});
it.each(["edit", "draft"])(
  "rejects baseline confirmation when a change source starts a nested %s",
  (kind) => {
    const { p, editor } = sample();
    let nested = false;
    const c = createWorksheetChanges(
      {
        getWorkbook: editor.getWorkbook,
        subscribeChanges: editor.subscribeChanges,
        getChangeRevision() {
          const revision = editor.getChangeRevision();
          if (nested) {
            nested = false;
            if (kind === "edit") editor.apply(revision, [{ ...a, value: 17 }]);
            else p.draft("18");
          }
          return revision;
        },
      },
      p,
    );
    editor.apply(0, [{ ...a, value: 3 }]);
    nested = true;
    expect(c.accept(c.getSnapshot())).toBe(false);
    expect(c.getSnapshot()).toMatchObject({ count: 1, saving: false });
    expect(c.list("s")[0]).toMatchObject({
      previous: "2",
      current: kind === "edit" ? "17" : "3",
    });
    if (kind === "draft") expect(p.getSnapshot().draft).toBe("18");
  },
);
it("abandons inspection as soon as the policy closes the review", () => {
  const { p, changes: c, editor } = sample();
  p.select({ row: 0, column: 1 });
  p.draft("4");
  p.commit();
  editor.apply(1, [{ ...a, value: 9 }]);
  const policy = vi.fn(() => {
    c.dispose();
    return true;
  });
  registerCopyPolicy(p, policy);
  expect(c.list("s")).toEqual([]);
  expect(policy).toHaveBeenCalledTimes(1);
});
it("never authorizes a newer revision using the previous presenter state", () => {
  const { p, changes: c, editor } = sample();
  const calls: string[] = [];
  registerCopyPolicy(p, () => p.getSnapshot().revision === 0);
  editor.subscribeChanges(() => calls.push(c.list("s")[0].current));
  editor.apply(0, [{ ...a, value: 21 }]);
  expect(calls).toEqual(["Protected"]);
  expect(c.list("s")[0].current).toBe("Protected");
});
it("conceals edits from a source diverging from the presenter despite a shared initial book", () => {
  const { p, editor } = sample();
  const other = createWorkbookEditor(editor.getWorkbook());
  const c = createWorksheetChanges(other, p);
  other.apply(0, [{ ...a, value: 975 }]);
  const [detail] = c.list("s");
  expect(detail).toMatchObject({ previous: "Protected", current: "Protected" });
  expect(c.jump(detail)).toBe(false);
  expect(c.accept(c.getSnapshot())).toBe(false);
  c.dispose();
});

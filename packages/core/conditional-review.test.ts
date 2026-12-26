import { it, expect } from "vitest";
import {
  createAuthoredWorkbook,
  createWorkbook,
  createWorkbookEditor,
  createWorkbookPresenter,
  createWorksheetChanges,
  reviewConditionalFormatting,
  parseAddress,
  readStoredCell,
  reviewDeletion,
  type ConditionalRule,
} from "./src/index.js";

const at = (text: string) => ({ ...parseAddress(text), sheetId: "sales" });
const range = { ...at("C2"), rows: 3, columns: 1 };
const base = {
  ...range,
  expression: "C2>=$I$2",
  appearance: { fill: "#ABEDCC", bold: true },
  stop: true,
};
function sample(rules: ConditionalRule[] = []) {
  const { editor, entry } = createAuthoredWorkbook({
    source: "new",
    formulas: true,
    workbook: createWorkbook([
      {
        id: "sales",
        name: "Sales",
        cells: [
          { ...at("C2"), value: 2 },
          { ...at("C3"), value: 3 },
          { ...at("C4"), value: 4 },
          { ...at("I2"), value: 3 },
          { ...at("I3"), value: "East" },
          { ...at("D2"), value: { formula: "C2*2" } },
        ],
      },
      { id: "inv", name: "Inventory" },
    ]),
  });
  const p = createWorkbookPresenter(editor, { entry });
  if (rules.length) editor.setConditions(0, rules);
  p.select(at("C4"));
  p.extend(at("C2"));
  return { editor, p, review: () => reviewConditionalFormatting(p) };
}
it("anchors a reversed physical selection at its top left and repaints after precedent edits and history", () => {
  const { p, editor, review } = sample();
  const changes = createWorksheetChanges(editor, p);
  const draft = review();
  expect(draft.range).toBe("C2:C4");
  expect(draft.anchor).toBe("C2");
  const add = draft.preview({
    expression: " =C2>=$I$2 ",
    fill: "#ABEDCC",
    stop: true,
  });
  expect(add).toMatchObject({ outcome: "miss", range: "C2:C4", anchor: "C2" });
  expect(editor.canUndo()).toBe(false);
  expect(changes.getSnapshot().dirty).toBe(false);
  add.apply();
  expect(changes.getSnapshot()).toMatchObject({
    conditions: true,
    count: 0,
    dirty: true,
  });
  expect(() => add.apply()).toThrow();
  const fills = () =>
    p
      .project(4, 4)
      .rows.slice(1)
      .map((row) => row.cells[2].appearance?.fill);
  expect(fills()).toEqual([undefined, "#ABEDCC", "#ABEDCC"]);
  editor.apply(1, [{ ...at("I2"), value: 4 }]);
  expect(fills()).toEqual([undefined, undefined, "#ABEDCC"]);
  editor.undo();
  expect(fills()).toEqual([undefined, "#ABEDCC", "#ABEDCC"]);
  editor.redo();
  expect(fills()).toEqual([undefined, undefined, "#ABEDCC"]);
  editor.undo();
  const reset = review();
  reset.remove(reset.rules[0]);
  expect(fills()).toEqual([undefined, undefined, undefined]);
  expect(changes.getSnapshot().dirty).toBe(false);
  editor.undo();
  expect(fills()).toEqual([undefined, "#ABEDCC", "#ABEDCC"]);
  expect(readStoredCell(editor.getWorkbook().sheets[0], at("C3"))).toBe(3);
});
it("targets one duplicate at its original priority and preserves all other metadata", () => {
  const other = { ...base, sheetId: "inv" };
  const { editor, p, review } = sample([base, base, other]);
  p.select(at("C3"));
  const r = review();
  const entry = r.rules[1];
  expect(r.rules.map((e) => e.relation)).toEqual([
    "overlap",
    "overlap",
    "other",
  ]);
  expect(Object.isFrozen(entry)).toBe(true);
  expect(() => r.remove({ ...entry })).toThrow();
  expect(() => r.remove(review().rules[1])).toThrow();
  expect(() => r.remove(r.rules[2])).toThrow();
  r.preview({ expression: base.expression }, entry).apply();
  expect(editor.getWorkbook().revision).toBe(1);
  const update = r.preview({ expression: "C2=2", fill: "#FFFF00" }, entry);
  expect(update).toMatchObject({
    outcome: "match",
    range: "C2:C4",
    anchor: "C2",
  });
  update.apply();
  expect(editor.getWorkbook().conditions).toEqual([
    base,
    {
      ...base,
      expression: "C2=2",
      appearance: { ...base.appearance, fill: "#FFFF00" },
    },
    other,
  ]);
  expect(() => r.remove(entry)).toThrow();
  editor.undo();
  const next = review();
  next.remove(next.rules[1]);
  expect(editor.getWorkbook().conditions).toEqual([base, other]);
  expect(editor.undo()).toBe(true);
  expect(editor.getWorkbook().conditions).toEqual([base, base, other]);
});
it("resolves stop and priority in a bounded preview and never trusts a formula input", () => {
  const { editor, review } = sample([{ ...base, expression: "C2=2" }]);
  const plan = review();
  expect(plan.rules[0].relation).toBe("exact");
  expect(plan.preview({ expression: "C2<3", fill: "#123456" }).outcome).toBe(
    "blocked",
  );
  plan.preview({ expression: "C2=2", stop: false }, plan.rules[0]).apply();
  const second = review();
  expect(second.preview({ expression: "C2<3", fill: "#123456" })).toMatchObject(
    { outcome: "match", appearance: base.appearance },
  );
  for (const expression of ["D2>0", "C2<D2"])
    expect(second.preview({ expression, fill: "#123456" }).outcome).toBe(
      "skipped",
    );
  expect(editor.getWorkbook().revision).toBe(2);
});
it("validates the existing local comparison language including blank operands and far edges", () => {
  const { review, editor, p } = sample();
  const r = review();
  const check = (expression: string) =>
    r.preview({ expression, fill: "#123456" }).outcome;
  for (const expr of [
    'I3="east"',
    "C2<TRUE",
    "C2>=$I$2",
    "C2>B2",
    "$C2=2",
    "H2=0",
  ])
    expect(["miss", "match"]).toContain(check(expr));
  for (const expr of [
    "",
    "=",
    "5",
    "5>C2",
    "C2>",
    "C2>SUM(C2)",
    "C2>Inventory!A1",
    "C2>C3:C4",
    "C2>-2",
    "C2>$A1048576",
    "C2=" + "1".repeat(256),
  ])
    expect(() => check(expr)).toThrow();
  expect(() => r.preview({ expression: "C2>3", fill: "red" })).toThrow();
  expect(() => r.preview({ expression: "C2>3" })).toThrow();
  expect(editor.canUndo()).toBe(false);
  p.selectColumn(2);
  const column = review();
  expect(column.range).toBe("C1:C1048576");
  expect(() =>
    column.preview({ expression: "C2>2", fill: "#123456" }),
  ).toThrow();
  expect(column.preview({ expression: "C1>2", fill: "#123456" }).outcome).toBe(
    "miss",
  );
});
it("enforces workbook capacity, exact selection, worksheet and presenter lifetimes", () => {
  const { editor, p, review } = sample(Array(32).fill(base));
  const r = review();
  expect(() => r.preview({ expression: "C2=2", fill: "#555555" })).toThrow(
    /32/,
  );
  const proposal = r.preview({ expression: "C2=2" }, r.rules[0]);
  p.select(at("B2"));
  expect(() => proposal.apply()).toThrow();
  expect(() => r.remove(r.rules[0])).toThrow();
  p.draft("pending");
  expect(review).toThrow();
  p.cancel();
  p.previewPaste("pending");
  expect(review).toThrow();
  p.cancel();
  const newer = review();
  p.activate("inv");
  p.activate("sales");
  expect(() => newer.remove(newer.rules[0])).toThrow();
  const pending = review();
  const stop = editor.registerValidator(() => {
    pending.dispose();
    return [];
  });
  expect(() => pending.remove(pending.rules[0])).toThrow();
  stop();
  const closed = review();
  p.dispose();
  expect(() => closed.remove(closed.rules[0])).toThrow();
  expect(editor.getWorkbook().revision).toBe(1);
});
it("rejects foreign presenters, preserves validator diagnostics and blocks structural changes with active rules", () => {
  const { editor, p, review } = sample();
  expect(() => reviewConditionalFormatting({ ...p })).toThrow();
  expect(() =>
    reviewConditionalFormatting(
      createWorkbookPresenter(createWorkbookEditor(editor.getWorkbook())),
    ),
  ).toThrow();
  const data = createAuthoredWorkbook({
    source: "new",
    workbook: editor.getWorkbook(),
  });
  expect(() =>
    reviewConditionalFormatting(
      createWorkbookPresenter(data.editor, { entry: data.entry }),
    ),
  ).toThrow();
  const change = review().preview({ expression: "C2>=$I$2", fill: "#123456" });
  const stop = editor.registerValidator((_, book, writes, meta, rules) =>
    rules
      ? [{ field: "rules", code: "locked", message: "Locked by host" }]
      : [],
  );
  expect(() => change.apply()).toThrow(/Locked by host/);
  stop();
  change.apply();
  p.selectRow(0);
  expect(() => reviewDeletion(p, "row")).toThrow(/conditional/);
  expect(() =>
    editor.previewReferences({
      kind: "insert",
      axis: "column",
      before: 8,
      sheetId: "sales",
      revision: 1,
    }),
  ).toThrow(/conditional/);
  expect(editor.getWorkbook().revision).toBe(1);
});
it("navigates to a distant rule on another sheet and stops for reentrant selection", () => {
  const { review, p } = sample([
    { ...base, sheetId: "inv", row: 49999, column: 25 },
  ]);
  const start = review();
  expect(start.goTo(start.rules[0])).toBe(true);
  expect(p.getSnapshot()).toMatchObject({
    sheetId: "inv",
    selection: { row: 49999, column: 25 },
  });
  p.activate("sales");
  const again = review();
  const stop = p.subscribe(() => {
    stop();
    p.select(at("D2"));
  });
  expect(again.goTo(again.rules[0])).toBe(false);
  expect(p.getSnapshot().selection).toEqual(parseAddress("D2"));
});
it("shows endpoint merge expansion and refuses partial interior merges", () => {
  const { p, editor, review } = sample();
  editor.applyLayout(0, [{ kind: "merge", ...at("B6"), rows: 1, columns: 2 }]);
  p.select(at("C6"));
  expect(review().range).toBe("B6:C6");
  p.select(at("C5"));
  p.extend(at("C7"));
  const bad = review();
  expect(bad.issue).toMatch(/merged/);
  expect(() => bad.preview({ expression: "C5>1", fill: "#123456" })).toThrow();
});
it("preserves source spelling and whitespace on a no-op, including after a preview is abandoned", () => {
  const original = { ...base, expression: " C2=2 " };
  const { review, editor } = sample([original]);
  const r = review();
  const entry = r.rules[0];
  r.preview({ expression: entry.rule.expression }, entry).apply();
  expect(editor.getWorkbook().revision).toBe(1);
  expect(editor.getWorkbook().conditions).toEqual([original]);
  const plan = r.preview({ expression: "C2=9" }, entry);
  r.dispose();
  r.dispose();
  expect(() => plan.apply()).toThrow(/closed/);
  expect(() => r.goTo(entry)).toThrow(/closed/);
  expect(editor.getWorkbook().revision).toBe(1);
});

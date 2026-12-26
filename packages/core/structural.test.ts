import { it, expect, vi } from "vitest";
import {
  createSpreadsheet,
  createWorkbook,
  readStoredCell,
  parseAddress,
  createCalculation,
  createDirtyTracker,
} from "./src/index.js";
const at = (s: string) => ({ ...parseAddress(s), sheetId: "s" });
const f = (s: string, formula: string) => ({ ...at(s), value: { formula } });
const insertion = {
  kind: "insert",
  axis: "row",
  sheetId: "s",
  before: 4,
  revision: 0,
} as const;
function fixture() {
  const editor = createSpreadsheet({
    workbook: createWorkbook([
      {
        id: "s",
        name: "Sales",
        cells: [
          { ...at("B5"), value: 3 },
          { ...at("C5"), value: 8 },
          f("D2", "$B$5 + B5"),
          f("D3", "SUM(B2:B10)"),
          f("D4", "SUM(B:B)"),
          f("D8", "B2"),
          f("E1", "D2+1"),
          f("A2", 'INDIRECT("B5")'),
          f("A3", '"B5"'),
        ],
      },
      {
        id: "r",
        name: "Summary",
        cells: [
          f("A1", "SUM(Sales!B2:B10)"),
          f("A2", "Sales!$B5"),
          f("A3", "B5"),
        ],
      },
    ]),
  });
  const calc = createCalculation(editor);
  const cell = (s: string, sheet = 0) =>
    readStoredCell(editor.getWorkbook().sheets[sheet], at(s));
  const query = () =>
    calc.dependencies().dependents({
      sheetId: "s",
      area: "B5",
      revision: editor.getChangeRevision(),
      match: "exact",
      limit: 10,
    });
  return { editor, calc, cell, query };
}
it("moves source coordinates, expands cross-sheet spans and preserves dirty history", () => {
  const { editor, cell, calc } = fixture(),
    tracker = createDirtyTracker(editor),
    listener = vi.fn();
  editor.subscribeChanges(listener);
  const p = editor.previewReferences(insertion);
  expect(p.formulas.some((x) => x.after === "SUM(Sales!B2:B11)")).toBe(true);
  expect(cell("B5")).toBe(3);
  expect(editor.commitReferences(p.token)).toBe(1);
  expect(cell("B6")).toBe(3);
  expect(cell("B5")).toBeUndefined();
  expect(cell("D9")).toEqual({ formula: "B2" });
  expect(cell("D2")).toEqual({ formula: "$B$6 + B6" });
  expect(cell("D3")).toEqual({ formula: "SUM(B2:B11)" });
  expect(cell("D4")).toEqual({ formula: "SUM(B:B)" });
  expect(cell("A2")).toEqual({ formula: 'INDIRECT("B5")' });
  expect(cell("A2", 1)).toEqual({ formula: "Sales!$B6" });
  expect(cell("A3", 1)).toEqual({ formula: "B5" });
  expect(calc.read(at("E1"))).toBe(7);
  expect(listener).toHaveBeenCalledOnce();
  expect(tracker.hasCell(at("B5"))).toBe(true);
  editor.undo();
  expect(cell("B5")).toBe(3);
  expect(tracker.hasCell(at("B5"))).toBe(false);
  editor.redo();
  expect(cell("D9")).toEqual({ formula: "B2" });
});
it("shifts fixed columns during insertion and moves formula owners independently", () => {
  const { editor, cell } = fixture();
  editor.commitReferences(
    editor.previewReferences({ ...insertion, axis: "column", before: 1 }).token,
  );
  expect(cell("E2")).toEqual({ formula: "$C$5 + C5" });
  expect(cell("A2", 1)).toEqual({ formula: "Sales!$C5" });
  expect(cell("E4")).toEqual({ formula: "SUM(C:C)" });
});
it("retargets only reviewed static occurrence IDs and leaves dynamic, overlapping and downstream reads alone", () => {
  const { editor, query, cell, calc } = fixture();
  const ids = query()
    .matches.filter((x) => x.owner.sheetId === "s" && x.kind === "static")
    .map((m) => m.id);
  const request = {
    kind: "retarget" as const,
    revision: 0,
    from: at("B5"),
    to: at("C5"),
    ids,
  };
  const p = editor.previewReferences(request);
  expect(p.formulas).toHaveLength(1);
  expect(p.excluded).toBeGreaterThan(0);
  editor.commitReferences(p.token);
  expect(cell("D2")).toEqual({ formula: "$C$5 + C5" });
  expect(cell("D3")).toEqual({ formula: "SUM(B2:B10)" });
  expect(cell("A3")).toEqual({ formula: '"B5"' });
  expect(calc.read(at("E1"))).toBe(17);
  expect(calc.read(at("A2"))).toBe(3);
  editor.undo();
  expect(calc.read(at("E1"))).toBe(7);
  editor.redo();
  expect(calc.read(at("E1"))).toBe(17);
});
it("rejects stale, cancelled, protected, overflow and unsupported edits atomically", () => {
  const { editor, cell } = fixture();
  const p = editor.previewReferences(insertion);
  editor.apply(0, [{ ...at("B5"), value: 4 }]);
  expect(() => editor.commitReferences(p.token)).toThrow();
  expect(cell("D2")).toEqual({ formula: "$B$5 + B5" });
  const next = { ...insertion, revision: 1 };
  const q = editor.previewReferences(next);
  editor.cancelReferences(q.token);
  expect(() => editor.commitReferences(q.token)).toThrow();
  let allowed = true;
  const guarded = editor.previewReferences(next, {
    allow: () => allowed,
    version: () => 1,
  });
  allowed = false;
  expect(() => editor.commitReferences(guarded.token)).toThrow();
  expect(() =>
    editor.previewReferences(next, { allow: () => false, version: () => 1 }),
  ).toThrow();
  expect(editor.getChangeRevision()).toBe(1);
  for (const item of [
    f("A1", "UNKNOWN(B5)"),
    { ...at("A1048576"), value: 1 },
  ]) {
    const other = createSpreadsheet({
      workbook: createWorkbook([{ id: "s", name: "Sales", cells: [item] }]),
    });
    expect(() => other.previewReferences(insertion)).toThrow();
    expect(other.canUndo()).toBe(false);
  }
});
import { createAgentReader, createAgentWriter } from "./src/index.js";
it("retires agent bindings on structural commit, undo and redo", async () => {
  const editor = createSpreadsheet({
    workbook: createWorkbook([
      {
        id: "s",
        name: "Sales",
        cells: ["Name", "private", "visible"].map((value, row) => ({
          row,
          column: 0,
          value,
        })),
      },
    ]),
  });
  const table = {
    id: "orders",
    row: 0,
    column: 0,
    sheetId: "s",
    fields: ["Name"],
    rows: 2,
  };
  const policy = {
    actor: "analyst",
    version: () => 0,
    row: (row: number) => row === 2,
    field: () => true,
    write: () => true,
  };
  const writer = createAgentWriter({ editor, table }, policy);
  const bind = () => createAgentReader(editor, table, policy);
  const first = bind();
  editor.commitReferences(
    editor.previewReferences({ ...insertion, before: 1 }).token,
  );
  expect(
    await first.readRange({
      version: 1,
      revision: 1,
      fields: ["Name"],
      limit: 1,
    }),
  ).toMatchObject({ code: "invalid_binding" });
  expect(
    writer.preview({
      version: 1,
      baseRevision: 1,
      transactionId: "write",
      operations: [
        { row: 2, field: "Name", expected: "private", value: "leak" },
      ],
    }).ok,
  ).toBe(false);
  const second = bind();
  editor.undo();
  expect(second.describe().ok).toBe(false);
  const third = bind();
  editor.redo();
  expect(third.describe().ok).toBe(false);
});
it("rechecks structural policy during undo and redo, and rejects self-retarget", () => {
  const { editor } = fixture();
  let allowed = true;
  const policy = { version: () => 1, allow: () => allowed };
  expect(() =>
    editor.previewReferences(
      {
        kind: "retarget",
        revision: 0,
        from: at("B5"),
        to: at("B5"),
        ids: ['["s",1,3]@0'],
      },
      policy,
    ),
  ).toThrow();
  editor.commitReferences(editor.previewReferences(insertion, policy).token);
  allowed = false;
  expect(() => editor.undo()).toThrow();
  expect(editor.getChangeRevision()).toBe(1);
  allowed = true;
  editor.undo();
  allowed = false;
  expect(() => editor.redo()).toThrow();
  expect(editor.getChangeRevision()).toBe(2);
});
it("compares error cells by error code after insertion", () => {
  const editor = createSpreadsheet({
    workbook: createWorkbook([
      {
        id: "s",
        name: "Sales",
        cells: [0, 1].map((row) => ({
          row,
          column: 0,
          value: { error: "#DIV/0!" },
        })),
      },
    ]),
  });
  const tracker = createDirtyTracker(editor);
  editor.commitReferences(
    editor.previewReferences({ ...insertion, before: 0 }).token,
  );
  expect(tracker.hasCell(at("A2"))).toBe(false);
});
it("checks moved coordinates even if occupants have equal values", () => {
  const editor = createSpreadsheet({
    workbook: createWorkbook([
      {
        id: "s",
        name: "Sales",
        cells: [0, 1].map((row) => ({ row, column: 0, value: 1 })),
      },
    ]),
  });
  let protectedRow = -1;
  const policy = {
    version: () => protectedRow + 1,
    allow: (c: { row: number }) => c.row !== protectedRow,
  };
  editor.commitReferences(
    editor.previewReferences({ ...insertion, before: 0 }, policy).token,
  );
  protectedRow = 1;
  expect(() => editor.undo()).toThrow();
});
it("counts authorized overlaps when retargeting one direct occurrence", () => {
  const { editor, query } = fixture();
  const ids = [
    query().matches.find((m) => m.owner.sheetId === "s" && m.kind === "static")!
      .id,
  ];
  const p = editor.previewReferences(
    { kind: "retarget", revision: 0, from: at("B5"), to: at("C5"), ids },
    { version: () => 1, allow: (c) => c.sheetId === "s" },
  );
  expect(p.excluded).toBe(3);
});
it("charges retained permission coordinates even for identical moved values", () => {
  const editor = createSpreadsheet({
    workbook: createWorkbook([
      {
        id: "s",
        name: "Sales",
        cells: ["A1", "A2", "A3"].map((s) => ({ ...at(s), value: 1 })),
      },
    ]),
  });
  editor.commitReferences(
    editor.previewReferences(
      { ...insertion, before: 0 },
      { allow: () => true, version: () => 1 },
    ).token,
  );
  expect(editor.history().cells).toBe(6);
});
it("rejects unsupported external metadata before changing dependencies", () => {
  const { editor, query } = fixture(),
    before = editor.getWorkbook(),
    links = query(),
    history = editor.history();
  expect(() =>
    editor.previewReferences(insertion, {
      allow: () => true,
      version: () => 1,
      unsupportedMetadata: true,
    }),
  ).toThrow(/metadata/);
  expect(editor.getWorkbook()).toBe(before);
  expect(editor.history()).toEqual(history);
  expect(query()).toEqual(links);
});

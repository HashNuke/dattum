import { expect, it } from "vitest";
import {
  createWorkbook,
  createWorkbookEditor,
  parseAddress,
  type StoredValue,
  type ReferencePolicy,
} from "./src/index.js";
import { planDeletion } from "./src/delete-plan.js";
const at = (name: string, sheetId = "s") => ({
  ...parseAddress(name),
  sheetId,
});
const lines = { sheetId: "s", axis: "row", start: 1, count: 2 } as const;
const selected = { row: 1, column: 1, rows: 2, columns: 1 };
function workbook(
  s: Record<string, StoredValue>,
  other: Record<string, StoredValue> = {},
) {
  const sheet = (
    id: string,
    name: string,
    map: Record<string, StoredValue>,
  ) => ({
    id,
    name,
    cells: Object.entries(map).map(([a, value]) => ({ ...at(a), value })),
  });
  return createWorkbook([sheet("s", "Sales", s), sheet("o", "Other", other)]);
}
it("counts lost inputs outside the selection and separates removed, moved and rewritten owners", () => {
  const book = workbook(
    {
      A2: 1,
      B2: { formula: "10+9" },
      B3: false,
      A4: 3,
      A5: 4,
      B4: { formula: "SUM(A1:A5)" },
      C4: { formula: 'INDIRECT("A4")' },
    },
    {
      A1: { formula: "Sales!$A2+Sales!A3" },
      B1: { formula: "SUM(Sales!A:A)" },
      C1: { formula: "Sales!$A$5" },
      D1: { formula: "SUM(A:A)" },
    },
  );
  const { writes, impact } = planDeletion(book, lines, selected, true);
  expect(impact).toMatchObject({
    removed: 3,
    outside: 1,
    moved: 4,
    removedFormulas: 1,
    movedFormulas: 2,
    rewrittenFormulas: 3,
    brokenFormulas: 1,
    brokenReferences: 2,
    unchangedFormulas: 1,
  });
  expect(writes).toContainEqual({
    ...at("B2"),
    value: { formula: "SUM(A1:A3)" },
  });
  expect(writes).toContainEqual({
    ...at("C2"),
    value: { formula: 'INDIRECT("A4")' },
  });
  expect(writes).toContainEqual({
    ...at("A1", "o"),
    value: { formula: "#REF!+#REF!" },
  });
  expect(writes).toContainEqual({
    ...at("C1", "o"),
    value: { formula: "Sales!$A$3" },
  });
  expect(writes).not.toContainEqual(expect.objectContaining(at("B1", "o")));
  expect(impact.examples).toContainEqual({
    kind: "removed",
    from: at("B2"),
    before: "10+9",
  });
  expect(impact.examples).toContainEqual({
    kind: "changed",
    from: at("A1", "o"),
    to: at("A1", "o"),
    before: "Sales!$A2+Sales!A3",
    after: "#REF!+#REF!",
  });
  expect(Object.isFrozen(impact.examples)).toBe(true);
  expect(impact.examples.every(Object.isFrozen)).toBe(true);
});
it("compacts overlapping writes once with falsy destinations taking priority", () => {
  const book = workbook({ A2: "gone", A4: false, A5: "", A6: 0, A8: "tail" });
  const { writes } = planDeletion(book, lines, selected, true);
  expect(writes).toHaveLength(6);
  for (const [pos, value] of [
    ["A2", false],
    ["A3", ""],
    ["A4", 0],
    ["A5", undefined],
    ["A6", "tail"],
    ["A8", undefined],
  ] as const)
    expect(writes).toContainEqual({ ...at(pos), value });
});
it("caps source examples without truncating counts or changes", () => {
  const book = workbook(
    Object.fromEntries(
      Array.from({ length: 25 }, (_, i) => ["A" + (i + 2), { formula: "B2" }]),
    ),
  );
  const { impact } = planDeletion(book, lines, selected, true);
  expect(impact.examples).toHaveLength(20);
  expect(impact.brokenFormulas).toBe(23);
  expect(impact.removedFormulas).toBe(2);
});
it("never authorizes a formula change through a scalar grant", () => {
  for (const b of [
    workbook({ A2: { formula: "A1" } }),
    workbook({ A4: { formula: "1" } }),
    workbook({}, { A1: { formula: "Sales!A2" } }),
  ])
    expect(() => planDeletion(b, lines, selected, false)).toThrow(
      /formula editing/i,
    );
  expect(
    planDeletion(
      workbook({ A1: { formula: "1" }, A2: 123 }),
      lines,
      selected,
      false,
    ).impact.removed,
  ).toBe(1);
});
it("refuses a deleted cache, unsupported source, unknown sheet and cached dependent", () => {
  for (const b of [
    workbook({ A2: { formula: "A1", cached: 0 } }),
    workbook({ A2: { formula: "YEAR(A1)" } }),
    workbook({ A2: { formula: "Missing!B1" } }),
    workbook({}, { A1: { formula: "Sales!A3", cached: false } }),
  ])
    expect(() => planDeletion(b, lines, selected, true)).toThrow(
      /cached|unsupported|unresolved/i,
    );
});
it("checks deleted cells, surviving destinations, unchanged linked readers and other sheets", () => {
  function deny(a: string, verb: "read" | "write", id = "s"): ReferencePolicy {
    const c = at(a, id);
    return {
      version: () => 1,
      allow: (cell, action) =>
        action !== verb ||
        cell.sheetId !== id ||
        cell.column !== c.column ||
        cell.row !== c.row,
    };
  }
  const b = workbook(
    { A2: 1, B3: 2, C4: 3 },
    { B1: { formula: "Sales!A3" }, C1: { formula: "SUM(Sales!A:A)" } },
  );
  for (const policy of [
    deny("A2", "read"),
    deny("A2", "write"),
    deny("B3", "write"),
    deny("C4", "write"),
    deny("C2", "write"),
    deny("B1", "write", "o"),
    deny("C1", "read", "o"),
  ])
    expect(() => planDeletion(b, lines, selected, true, policy)).toThrowError(
      /^Protected reference$/,
    );
  expect(() =>
    planDeletion(
      workbook({ A3: 42 }),
      { ...lines, count: 1 },
      selected,
      true,
      deny("A2", "write"),
    ),
  ).toThrowError(/^Protected reference$/);
});
it("keeps all host-owned definitions off the affected sheet until structural support exists", () => {
  const editor = createWorkbookEditor(workbook({ A1: "Name", A2: "Tea" }));
  editor.defineTable(0, {
    name: "Products",
    sheetId: "s",
    row: 0,
    column: 0,
    rows: 2,
    columns: 1,
  });
  expect(() =>
    planDeletion(editor.getWorkbook(), lines, selected, true),
  ).toThrow(/table/i);
  editor.undo();
  editor.setConditions(editor.getChangeRevision(), [
    {
      ...at("A1"),
      rows: 3,
      columns: 1,
      expression: "A1=1",
      appearance: { bold: true },
    },
  ]);
  expect(() =>
    planDeletion(editor.getWorkbook(), lines, selected, true),
  ).toThrow(/conditional/i);
  expect(
    planDeletion(
      editor.getWorkbook(),
      { ...lines, sheetId: "o" },
      selected,
      true,
    ).writes,
  ).toHaveLength(0);
});
it("discloses surviving dynamic references without interpreting or shifting quoted addresses", () => {
  const plan = planDeletion(
    workbook(
      { A1: { formula: 'INDIRECT("A4")' }, A4: 1 },
      {
        A1: { formula: 'IF(1,INDIRECT("Sales!A2"),2)' },
        B1: { formula: '"INDIRECT(A1)"' },
      },
    ),
    lines,
    selected,
    true,
  );
  expect(plan.impact.dynamicFormulas).toBe(2);
  expect(() =>
    planDeletion(
      workbook({ A1: { formula: 'INDIRECT("A4")', cached: 1 }, A4: 1 }),
      lines,
      selected,
      true,
    ),
  ).toThrow(/cached/i);
});
it("does not distinguish types of inaccessible invalid sources", () => {
  const block: ReferencePolicy = { version: () => 1, allow: () => false };
  for (const formula of ["unsupported()", "Unknown!B1"]) {
    expect(() =>
      planDeletion(workbook({ A1: { formula } }), lines, selected, true, block),
    ).toThrowError(/^Protected reference$/);
  }
});
it("rejects downstream caches even across several sheets, large ranges and cycles, but keeps independent caches", () => {
  const value = { formula: "Sales!B1", cached: 5 };
  for (const formula of [
    "SUM(A:A)",
    "SUM(A2:A3)",
    "SUM(A4:A5)",
    'INDIRECT("A4")',
    "A3",
    "SUM(A2:A3)+Other!A1",
  ]) {
    const b = workbook({ A2: 2, A3: 3, B1: { formula } }, { A1: value });
    expect(() => planDeletion(b, lines, selected, true)).toThrow(/cached/i);
  }
  const chain = workbook(
    { A2: 2, A3: 3, B1: { formula: "SUM(A:A)" }, C1: { formula: "B1+1" } },
    { A1: { formula: "SUM(Sales!C1:D1)", cached: 6 } },
  );
  expect(() => planDeletion(chain, lines, selected, true)).toThrow(/cached/i);
  const unrelated = workbook(
    { A1: 5, B1: { formula: "A1" }, A2: 1 },
    { A1: value, B1: { formula: "1+2", cached: 3 } },
  );
  expect(planDeletion(unrelated, lines, selected, true).impact.removed).toBe(1);
  const cycle = workbook(
    { A1: { formula: "B1" }, B1: { formula: "A1" }, A2: 1 },
    { A1: value },
  );
  expect(planDeletion(cycle, lines, selected, true).impact.removed).toBe(1);
});
it("charges nonmatching candidates at a sparse gap to the cache traversal limit", () => {
  const book = createWorkbook([
    { id: "s", name: "Sales", cells: [{ row: 1, column: 0, value: 1 }] },
    {
      id: "o",
      name: "Other",
      cells: Array.from({ length: 1024 }, (_, i) => ({
        row: (i % 16) + (i % 16 >= 8 ? 1 : 0),
        column: Math.floor(i / 16),
        value: { formula: "SUM(9:9)", cached: 0 },
      })),
    },
  ]);
  expect(() => planDeletion(book, lines, selected, true)).toThrow(
    /too many cached/i,
  );
});
it("requires permission at every intermediate owner on a cache path", () => {
  const policy: ReferencePolicy = {
    version: () => 1,
    allow: (c) => !(c.sheetId === "s" && c.column === 2),
  };
  for (const formula of ["B1", "1"]) {
    const book = workbook(
      { A2: 2, A3: 3, B1: { formula: "SUM(A:A)" }, C1: { formula } },
      { A1: { formula: "Sales!C1", cached: 5 } },
    );
    expect(() =>
      planDeletion(book, lines, selected, true, policy),
    ).toThrowError(/^Protected reference$/);
  }
});

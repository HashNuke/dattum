import { expect, it } from "vitest";
import { createFormulaSheet, type StoredCell } from "@dattum/formulas";

const identity = { id: "s", name: "Sales" };
it("indexes a detached, sparse sheet in row-major order", () => {
  const expression = { formula: "B2", cached: 54 };
  const cells: StoredCell[] = [
    { row: 1048575, column: 16383, value: 7 },
    { row: 1, column: 1, value: expression },
    { row: 0, column: 3, value: "=1" },
    { row: 1, column: 0, value: 0 },
  ];
  const sheet = createFormulaSheet({ ...identity, cells });
  expression.formula = "A1";
  cells.length = 0;
  expect(sheet.read({ row: 1, column: 1 })).toEqual({
    formula: "B2",
    cached: 54,
  });
  expect(sheet.read({ row: 0, column: 0 })).toBeUndefined();
  expect([...sheet.cells()].map((x) => x.value)).toEqual([
    "=1",
    0,
    { formula: "B2", cached: 54 },
    7,
  ]);
  expect([
    ...sheet.range({ top: 0, bottom: 1048575, left: 1, right: 3 }),
  ]).toEqual([
    { row: 0, column: 3 },
    { row: 1, column: 1 },
  ]);
  expect([
    ...sheet.range({
      top: 1048575,
      bottom: 1048575,
      left: 16383,
      right: 16383,
    }),
  ]).toEqual([{ row: 1048575, column: 16383 }]);
  expect(() => sheet.read({ row: 1048576, column: 0 })).toThrow(RangeError);
  expect(Object.isFrozen(sheet)).toBe(true);
  for (const entry of sheet.cells()) expect(Object.isFrozen(entry)).toBe(true);
});
it("checks duplicate positions, source types and worksheet limits", () => {
  const add = (...cells: StoredCell[]) =>
    createFormulaSheet({ ...identity, cells });
  const first = { row: 0, column: 0, value: 1 };
  expect(() => add(first, first)).toThrow(/duplicate/i);
  for (const row of [-1, 0.5, 1048576])
    expect(() => add({ ...first, row })).toThrow(RangeError);
  for (const column of [-1, 0.5, 16384])
    expect(() => add({ ...first, column })).toThrow(RangeError);
  for (const value of [
    Infinity,
    NaN,
    null,
    undefined,
    { formula: "=A1" },
    { formula: "" },
    { formula: "A1", cached: NaN },
    { error: "" },
  ]) {
    expect(() => add({ ...first, value } as StoredCell)).toThrow(TypeError);
  }
  expect(() => createFormulaSheet({ ...identity, name: " " })).toThrow();
  expect(() => createFormulaSheet({ ...identity, id: "" })).toThrow();
});

it("finds narrow or empty windows among 50,000 rows without revisiting the input", () => {
  let visits = 0;
  function* cells() {
    for (let row = 49999; row >= 0; row--) {
      visits++;
      yield { row, column: row % 4, value: row };
    }
  }
  const sheet = createFormulaSheet({ ...identity, cells: cells() });
  for (let row = 45000; row < 50000; row++) {
    const found = [
      ...sheet.range({ top: row, bottom: row, left: 0, right: 0 }),
    ];
    expect(found).toHaveLength(row % 4 === 0 ? 1 : 0);
  }
  expect(visits).toBe(50000);
});

it("validates the same source, cache, error and cell address that it uses", () => {
  let formula = 0,
    cached = 0,
    error = 0,
    row = 0;
  const sheet = createFormulaSheet({
    ...identity,
    cells: [
      {
        row: 0,
        column: 0,
        value: {
          get formula() {
            return formula++ ? "=oops" : "2+3";
          },
          get cached() {
            return cached++ ? NaN : 5;
          },
        },
      },
      {
        row: 1,
        column: 0,
        value: {
          get error() {
            return error++ ? "" : "#N/A";
          },
        },
      },
    ],
  });
  expect(
    sheet.read({
      get row() {
        return row++;
      },
      column: 0,
    }),
  ).toEqual({ formula: "2+3", cached: 5 });
  expect(sheet.read({ row: 1, column: 0 })).toEqual({ error: "#N/A" });
  expect([formula, cached, error, row]).toEqual([1, 1, 1, 1]);
});
it("rejects invalid range bounds before yielding a value", () => {
  const sheet = createFormulaSheet({
    ...identity,
    cells: [{ row: 0, column: 0, value: 1 }],
  });
  const rect = { top: 0, bottom: 3, left: 0, right: 5 };
  for (const bad of [
    { top: NaN },
    { left: -1 },
    { bottom: 1048576 },
    { right: 16384 },
    { top: 4 },
    { left: 6 },
  ]) {
    expect(() => [...sheet.range({ ...rect, ...bad })]).toThrow(RangeError);
  }
});

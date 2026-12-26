import { it, expect } from "vitest";
import {
  createWorkbook,
  createSpreadsheet,
  createCalculation,
  copyFormula,
  parseAddress,
  type StoredValue,
} from "./src/index.js";
const at = (a: string, sheetId = "s") => ({ ...parseAddress(a), sheetId });
const cell = (a: string, value: StoredValue) => ({ ...parseAddress(a), value });
const f = (a: string, formula: string) => cell(a, { formula });
function sales() {
  const editor = createSpreadsheet({
    workbook: createWorkbook([
      {
        id: "s",
        name: "Sales",
        cells: [
          cell("C2", 2),
          cell("D2", 4.5),
          f("E2", "C2*D2"),
          f("E3", "1+1"),
          f("F1", "SUM(E:E)"),
        ],
      },
      { id: "r", name: "Report", cells: [f("A1", "Sales!E2+1")] },
    ]),
  });
  return editor;
}
it("recomputes only dependent formulas and agrees with a full rebuild after undo", () => {
  const editor = sales(),
    calc = createCalculation(editor);
  const read = () => [
    calc.read(at("E2")),
    calc.read(at("F1")),
    calc.read(at("A1", "r")),
  ];
  expect(read()).toEqual([9, 11, 10]);
  editor.apply(0, [{ ...at("C2"), value: 4 }]);
  expect(read()).toEqual([18, 20, 19]);
  expect(calc.stats()).toMatchObject({ revision: 1, evaluated: 3 });
  editor.applyFormulas(1, [{ ...at("E2"), formula: "F1" }]);
  expect(read()).toEqual(Array(3).fill({ error: "#CYCLE!" }));
  editor.undo();
  expect(read()).toEqual([18, 20, 19]);
  const full = createCalculation(editor);
  for (const a of ["E2", "E3", "F1"])
    expect(calc.read(at(a))).toEqual(full.read(at(a)));
  editor.redo();
  expect(calc.read(at("F1"))).toEqual({ error: "#CYCLE!" });
  full.dispose();
  calc.dispose();
});
it("handles scalar coercion, typed range sums, laziness, errors and sparse open ranges", () => {
  const pairs = [
    ["-2^2^3", 64],
    ["5%*100", 5],
    ['"2"+TRUE+A9', 3],
    ["SUM(A1:A4)", 2],
    ['SUM("2",TRUE,A1:A4)', 5],
    ["IF(FALSE,F6,7)", 7],
    ["IF(1,8,1/0)", 8],
    ["1/0+#REF!", { error: "#DIV/0!" }],
    ["SUM(A:A)", 5],
    ["SUM(1048576:1048576)", 3],
    ["IF(A9=0,1,2)", 1],
    ['"x"&A9', "x"],
    ["Missing!A1", { error: "#REF!" }],
    ["UNKNOWN(1)", { error: "#NAME?" }],
    ["1E300*1E300", { error: "#NUM!" }],
  ] as const;
  const editor = createSpreadsheet({
    workbook: createWorkbook([
      {
        id: "s",
        name: "Sales",
        cells: [
          cell("A1", 2),
          cell("A2", true),
          cell("A3", "4"),
          cell("A1048576", 3),
          ...pairs.map(([source], i) => f("F" + (i + 1), source)),
        ],
      },
    ]),
  });
  const calc = createCalculation(editor);
  pairs.forEach(([source, result], i) =>
    expect(calc.read(at("F" + (i + 1))), source).toEqual(result),
  );
  calc.dispose();
});
it("copies mixed endpoints without changing quoted text and blocks off-grid references", () => {
  expect(
    copyFormula(`SUM($B5:B$10,'My sheet'!B5,$B$5,B:B,2:4)&"B5"`, {
      row: 1,
      column: 1,
    }),
  ).toBe(`SUM($B6:C$10,'My sheet'!C6,$B$5,C:C,3:5)&"B5"`);
  expect(() => copyFormula("A1", { row: -1, column: 0 })).toThrow();
});
it("evaluates long chains iteratively and drops replaced dependency edges", () => {
  const n = 12000;
  const editor = createSpreadsheet({
    workbook: createWorkbook([
      {
        id: "s",
        name: "Sales",
        cells: [
          ...Array.from({ length: n - 1 }, (_, i) =>
            f("A" + (i + 1), "A" + (i + 2) + "+1"),
          ),
          cell("A" + n, 1),
        ],
      },
    ]),
  });
  const calc = createCalculation(editor);
  expect(calc.read(at("A1"))).toBe(n);
  editor.applyFormulas(0, [{ ...at("A2"), formula: "2" }]);
  expect(calc.read(at("A1"))).toBe(3);
  expect(calc.stats().evaluated).toBe(2);
  editor.apply(1, [{ ...at("A" + n), value: 5 }]);
  expect(calc.read(at("A1"))).toBe(3);
  expect(calc.stats().evaluated).toBe(n - 3);
  calc.dispose();
});
it("unrelated population cannot change a small range's work budget", () => {
  const editor = createSpreadsheet({
    workbook: createWorkbook([
      {
        id: "s",
        name: "Sales",
        cells: [
          ...Array.from({ length: 9998 }, (_, row) => ({
            row,
            column: 0,
            value: 1,
          })),
          f("B1", "SUM(" + Array(100).fill("A1:A1").join(",") + ")"),
        ],
      },
    ]),
  });
  const calc = createCalculation(editor);
  expect(calc.read(at("B1"))).toBe(100);
  editor.apply(0, [{ ...at("C1"), value: 1 }]);
  calc.rebuild();
  expect(calc.read(at("B1"))).toBe(100);
  calc.dispose();
});

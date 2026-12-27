import { expect, it } from "vitest";
import {
  createCalculation,
  createAuthoredWorkbook,
  createWorkbook,
  parseAddress,
  parseFormula,
  readStoredCell,
  type StoredValue,
} from "./src/index.js";

const at = (s: string) => ({ ...parseAddress(s), sheetId: "s" });
const error = (error: string) => ({ error });
function fixture(cells: Record<string, StoredValue>) {
  const { editor, entry } = createAuthoredWorkbook({
    source: "new",
    formulas: true,
    workbook: createWorkbook([
      {
        id: "s",
        name: "Sheet",
        cells: Object.entries(cells).map(([ref, value]) => ({
          ...at(ref),
          value,
        })),
      },
    ]),
  });
  const calc = createCalculation(editor);
  const read = (...refs: string[]) => refs.map((ref) => calc.read(at(ref)));
  return { editor, entry, calc, read };
}

it("preserves scalar type for unary plus and leaves numeric coercion to its consumer", () => {
  const pairs = [
    ['+"ink"', "ink"],
    ['++"07"', "07"],
    ["+TRUE", true],
    ["+FALSE", false],
    ['-+"6"', -6],
    ['+"6"%', 0.06],
    ['+"7"+1', 8],
    ['+"07"=7', false],
    ["+TRUE=1", false],
    ['+A1&"x"', "x"],
    ['+A1=""', true],
    ["+A1", 0],
    ["+B1:B3", error("#VALUE!")],
    ["SUM(B1)", 0],
    ["SUM(+B1)", 45],
    ['IF(+"TRUE",8,9)', 8],
    ['IF(+"5",8,9)', error("#VALUE!")],
    ["+#N/A", error("#N/A")],
    ["+(1/0)", error("#DIV/0!")],
    ["+#REF!", error("#REF!")],
  ] as const;
  const { calc } = fixture({
    B1: "45",
    ...Object.fromEntries(
      pairs.map(([formula], i) => [
        "C" + (i + 1),
        { formula, cached: "wrong" },
      ]),
    ),
  });
  pairs.forEach(([source, value], i) =>
    expect(calc.read(at("C" + (i + 1))), source).toEqual(value),
  );
  calc.dispose();
});

it("distinguishes zero powers after numeric conversion and retains prior errors", () => {
  const pairs = [
    ["0^0", error("#NUM!")],
    ["(-0)^0", error("#NUM!")],
    ['"0"^-2', error("#DIV/0!")],
    ["FALSE^FALSE", error("#NUM!")],
    ["A1^A2", error("#NUM!")],
    ["0^-1", error("#DIV/0!")],
    ['"ink"^0', error("#VALUE!")],
    ['0^"ink"', error("#VALUE!")],
    ['(1/0)^"ink"', error("#DIV/0!")],
    ["0^#N/A", error("#N/A")],
    ["0^2", 0],
    ["2^0", 1],
    ["2^-1", 0.5],
    ["-2^2", 4],
    ["2^3^2", 64],
    ["10^500", error("#NUM!")],
  ] as const;
  const { calc } = fixture(
    Object.fromEntries(
      pairs.map(([formula], i) => ["C" + (i + 1), { formula }]),
    ),
  );
  pairs.forEach(([source, value], i) =>
    expect(calc.read(at("C" + (i + 1))), source).toEqual(value),
  );
  calc.dispose();
});

it("recomputes typed references, clears errors and agrees with a full rebuild and history", () => {
  const { calc, editor, read, entry } = fixture({
    A1: 5,
    B1: { formula: "+A1", cached: true },
    C1: { formula: "B1=5" },
    D1: { formula: "8*2" },
  });
  const check = (v: unknown, eq: unknown) => {
    const values = () => read("B1", "C1");
    expect(values()).toEqual([v, eq]);
    calc.rebuild();
    expect(values()).toEqual([v, eq]);
  };
  check(5, true);
  for (const value of ["5", true, undefined]) {
    entry.apply(editor.getChangeRevision(), at("A1"), entry.serialize(value));
    expect(calc.stats().evaluated).toBe(2);
    check(value ?? 0, false);
  }
  entry.applyFormula(editor.getChangeRevision(), at("A1"), "0^0");
  check(error("#NUM!"), error("#NUM!"));
  editor.undo();
  check(0, false);
  editor.redo();
  check(error("#NUM!"), error("#NUM!"));
  calc.dispose();
});
it("propagates zero-power errors to a range total and recovers after editing", () => {
  const { calc, editor, read } = fixture({
    A1: 0,
    B1: 1,
    C1: { formula: "A1^B1" },
    C2: 4,
    D1: { formula: "SUM(C1:C2)" },
  });
  expect(read("C1", "D1")).toEqual([0, 4]);
  for (const n of [0, -1, 1]) {
    editor.apply(editor.getChangeRevision(), [{ ...at("B1"), value: n }]);
    expect(calc.stats().evaluated).toBe(2);
    expect(read("C1", "D1")).toEqual(
      n > 0 ? [0, 4] : [0, 1].map(() => error(n < 0 ? "#DIV/0!" : "#NUM!")),
    );
  }
  calc.dispose();
});
it("retargets an INDIRECT runtime dependency through a prefixed address and restores it on undo", () => {
  const { calc, editor, read } = fixture({
    A1: "B5",
    B5: 3,
    C7: 9,
    D1: { formula: "INDIRECT(+A1)" },
  });
  const runtime = (area: string) =>
    calc
      .dependencies()
      .dependents({
        sheetId: "s",
        area,
        revision: editor.getChangeRevision(),
        limit: 5,
      })
      .matches.filter((m) => m.kind === "runtime").length;
  expect(read("D1")).toEqual([3]);
  expect(runtime("B5")).toBe(1);
  editor.apply(0, [{ ...at("A1"), value: "C7" }]);
  expect([runtime("B5"), runtime("C7")]).toEqual([0, 1]);
  editor.apply(1, [{ ...at("B5"), value: 7 }]);
  expect(calc.stats().evaluated).toBe(0);
  editor.apply(2, [{ ...at("C7"), value: 10 }]);
  expect(calc.stats().evaluated).toBe(1);
  expect(read("D1")).toEqual([10]);
  editor.undo();
  editor.undo();
  editor.undo();
  expect([runtime("B5"), runtime("C7")]).toEqual([1, 0]);
  expect(read("D1")).toEqual([3]);
  calc.dispose();
});
it("retains unary nodes, mixed anchors and occurrence spans through a row insertion", () => {
  const { calc, editor, read } = fixture({ B5: "09", C1: { formula: "+$B5" } });
  const p = editor.previewReferences({
    kind: "insert",
    axis: "row",
    sheetId: "s",
    before: 4,
    revision: 0,
  });
  editor.commitReferences(p.token);
  const cell = readStoredCell(editor.getWorkbook().sheets[0], at("C1"));
  expect(cell).toEqual({ formula: "+$B6" });
  const parsed = parseFormula((cell as { formula: string }).formula);
  expect(parsed.tree?.kind).toBe("unary");
  expect(parsed.references[0]).toMatchObject({
    start: 1,
    end: 4,
    first: { fixedRow: false, fixedColumn: true, row: 5 },
  });
  expect(read("C1")).toEqual(["09"]);
  calc.dispose();
});

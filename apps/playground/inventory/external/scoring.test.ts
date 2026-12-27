import { expect, it } from "vitest";
import type { StoredValue } from "@dattam/core";
import {
  observe,
  assess,
  compare,
  workbook,
  type Projection,
} from "./scoring.js";
import type { Scenario } from "./grid.js";

function view(...cells: StoredValue[]): Projection {
  return {
    dateSystem: 1900,
    sheets: [
      {
        name: "Data",
        arrays: [],
        followers: [],
        cells: cells.map((value, i) => ["A" + (i + 1), value]),
      },
    ],
  };
}
function row(n: number, excelValue: Scenario["excelValue"]): Scenario {
  return {
    sheet: "Data",
    id: "row" + n,
    ref: "A" + n,
    excelValue,
    functions: [],
  };
}

it("retains types, absolute and relative tolerances and the exact boundary", () => {
  expect(compare(0, 0)).toBe("exact");
  expect(compare(0, 5e-8)).toBe("value");
  expect(compare(0, 4.9e-8)).toBe("tolerance");
  expect(compare(1e9, 1e9 + 65)).toBe("tolerance");
  expect(compare(1e9, 1e9 + 90)).toBe("value");
  expect(compare(undefined, "")).toBe("tolerance");
  expect(compare(false, 0)).toBe("type");
  expect(compare(1, "1")).toBe("type");
  expect(compare({ error: "#N/A" }, "#N/A")).toBe("type");
  expect(compare({ error: "#N/A" }, { error: "#DIV/0!" })).toBe("error");
  expect(compare({ error: "#N/A" }, { error: "#N/A" })).toBe("exact");
});

it("recomputes every precedent without cached values and reacts to a real input", () => {
  const reference = view(
    4,
    { formula: "A1*2", cached: 800 },
    { formula: "A2+3", cached: 11 },
  );
  const cases = [
    row(3, 11),
    row(2, 800),
    { ...row(1, 4), skip: "not eligible" },
  ];
  expect(assess(reference, cases)).toEqual(["exact", "value"]);
  reference.sheets[0].cells[0][1] = 5;
  expect(assess(reference, cases)).toEqual(["value", "value"]);
  expect(assess(reference, [row(3, 999)])).toEqual(["reference"]);
});

it("gives no credit for plausible saved answers to unsupported calculations or their consumers", () => {
  const bad = { error: "#NAME?" };
  const reference = view(
    { formula: "TODAY()", cached: bad },
    { formula: "A1+1", cached: bad },
    { formula: "SUM(A1:A2)", cached: bad },
    { formula: 'INDIRECT("A1")', cached: bad },
    { formula: "1/0", cached: { error: "#DIV/0!" } },
    { formula: '"#N/A"', cached: { error: "#N/A" } },
    { formula: "IF(FALSE,A1,1)", cached: 1 },
    { formula: "1+", cached: 5 },
  );
  expect(
    assess(
      reference,
      [1, 2, 3, 4]
        .map((n) => row(n, "#NAME?"))
        .concat([row(5, "#DIV/0!"), row(6, "#N/A"), row(7, 1), row(8, 5)]),
    ),
  ).toEqual([
    "unsupported",
    "dependency",
    "dependency",
    "dependency",
    "exact",
    "type",
    "exact",
    "syntax",
  ]);
});

it("withholds spill anchors and output cells from the dependency graph", () => {
  const reference = view(
    { formula: "1", cached: 1 },
    2,
    { formula: "A2+1", cached: 3 },
    { formula: "SUM(A1:A2)", cached: 3 },
    { formula: "1", cached: 1 },
  );
  Object.assign(reference.sheets[0], {
    arrays: ["A1:A2", "A5"],
    followers: ["A2"],
  });
  expect(
    assess(reference, [
      { ...row(1, 1), spill: { excelRange: "A1:A2", excelValues: [[1], [2]] } },
      row(2, 2),
      row(3, 3),
      row(4, 3),
      row(5, 1),
    ]),
  ).toEqual(["spill", "spill", "dependency", "dependency", "array"]);
  const missing = view(
    { formula: "1", cached: 1 },
    { formula: "A3+1", cached: 1 },
  );
  missing.sheets[0].cells[1] = ["A4", { formula: "A3+1", cached: 1 }];
  Object.assign(missing.sheets[0], {
    arrays: ["A1:A3"],
    followers: ["A3", "A2"],
  });
  expect(assess(missing, [row(4, 1)])).toEqual(["dependency"]);
  expect(() =>
    assess(missing, [
      { ...row(1, 1), spill: { excelRange: "A1:A5", excelValues: [[1]] } },
    ]),
  ).toThrow(/spill/i);
});

it("requires the actual formula identity, typed Excel cache and every input", () => {
  const reference = view(4, { formula: "A1+1", cached: 5 });
  const cases = [row(2, 5)];
  const alternate = view(true, { formula: "A1+1", cached: false });
  const actual = view(4, { formula: "A1+1", cached: true });
  expect(
    assess(reference, cases, workbook(actual), workbook(reference)),
  ).toEqual(["exact"]);
  for (const [other, result] of [
    [view(4, 5), "missing"],
    [view(4, { formula: "1+4", cached: 5 }), "formula"],
    [view(4, { formula: "A1+1", cached: 5 }, "extra"), "inputs"],
    [alternate, "inputs"],
  ] as const) {
    expect(assess(reference, cases, workbook(other), workbook(other))).toEqual([
      result,
    ]);
  }
  expect(assess(view(4, { formula: "A1+1" }), cases)).toEqual(["reference"]);
  expect(() =>
    assess(reference, cases, workbook(reference), workbook(alternate)),
  ).toThrow(/control/i);
});

it("never labels an approximate reference agreement exact", () => {
  const target = view(4, { formula: "A1+1", cached: 5 });
  expect(assess(target, [row(2, 5.00000001)])).toEqual(["reference"]);
  expect(assess(view({ formula: "1+4.9E-8", cached: 1 }), [row(1, 1)])).toEqual(
    ["tolerance"],
  );
});
it("requires each spill shape to belong to the recorded owner", () => {
  const target = view(
    { formula: "1", cached: 1 },
    { formula: "2", cached: 2 },
    3,
  );
  Object.assign(target.sheets[0], { arrays: ["A2:A3"], followers: ["A3"] });
  expect(() =>
    assess(target, [
      { ...row(1, 1), spill: { excelRange: "A2:A3", excelValues: [[2], [3]] } },
    ]),
  ).toThrow(/spill/i);
});

it("does not award fallback errors from non-scalar references or their downstream formulas", () => {
  const value = { error: "#VALUE!" };
  const target = view(
    1,
    2,
    { formula: "A1:A2", cached: value },
    { formula: "A3+1", cached: value },
    { formula: "SUM(A1:A2)", cached: 3 },
    { formula: "A1:$A$1", cached: 1 },
    { formula: "IF(TRUE,A:A,0)", cached: value },
    { formula: "SUM(A1:A2*1)", cached: value },
    { formula: 'INDIRECT("A1:A2")', cached: { error: "#REF!" } },
  );
  expect(
    assess(target, [
      row(3, "#VALUE!"),
      row(4, "#VALUE!"),
      row(5, 3),
      row(6, 1),
      row(7, "#VALUE!"),
      row(8, "#VALUE!"),
      row(9, "#REF!"),
    ]),
  ).toEqual([
    "unsupported",
    "dependency",
    "exact",
    "exact",
    "unsupported",
    "unsupported",
    "unsupported",
  ]);
});

it("measures calculations without a required cache or a guessed result for a missing formula", () => {
  const source = view(
    { formula: "1+2" },
    { formula: "A1*2", cached: 123 },
    { formula: '""', cached: "x" },
    { formula: "1/0" },
    { formula: "TODAY()" },
    { formula: "A5+1" },
    { formula: "IF(FALSE,A5,7)" },
    { formula: '"#N/A"' },
    { formula: "A10" },
    { error: "#N/A" },
  );
  const cases = Array.from({ length: 11 }, (_, i) => row(i + 1, 0));
  const expected = [
    { state: "value", value: 3 },
    { state: "value", value: 6 },
    { state: "value", value: "" },
    { state: "value", value: { error: "#DIV/0!" } },
    { state: "unverified", reason: "unsupported" },
    { state: "unverified", reason: "dependency" },
    { state: "value", value: 7 },
    { state: "value", value: "#N/A" },
    { state: "value", value: { error: "#N/A" } },
    { state: "unverified", reason: "missing" },
    { state: "unverified", reason: "missing" },
  ];
  expect(observe(source, cases)).toEqual(expected);
  source.sheets[0].cells[1][1] = { formula: "A1*2", cached: false };
  expect(observe(source, cases)).toEqual(expected);
});

it("blocks both array shapes including a newly introduced spill child and every actual read", () => {
  const data = view(
    { formula: "1" },
    { formula: "2" },
    { formula: "A2+1" },
    { formula: 'INDIRECT("A2")' },
    { formula: "SUM(A1:A2)" },
    { formula: "IF(TRUE,A2,5)" },
    { formula: "IF(FALSE,A2,5)" },
    { formula: "-A2" },
    { formula: "A2=2" },
    { formula: 'A2&"x"' },
  );
  const other = structuredClone(data);
  other.sheets[0].arrays = ["A1:A2"];
  other.sheets[0].followers = ["A2"];
  const rows = data.sheets[0].cells.map((_, i) => row(i + 1, null));
  expect(observe(data, rows)[2]).toEqual({ state: "value", value: 3 });
  for (const [a, b] of [
    [data, other],
    [other, data],
  ]) {
    const outcomes = observe(a, rows, b);
    expect(outcomes[6]).toEqual({ state: "value", value: 5 });
    for (const [i, outcome] of outcomes.entries())
      if (i !== 6) expect(outcome).toMatchObject({ state: "unverified" });
  }
});

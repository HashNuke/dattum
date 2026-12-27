import { expect, it } from "vitest";
import type { StoredValue } from "@dattam/core";
import { inspectPair, type Input } from "./source-comparisons.js";
import type { Scenario } from "./grid.js";

const target = {
  id: "test",
  ref: "D11",
  sheet: "test",
  functions: [],
  excelValue: 7,
};
function data(...extras: [string, StoredValue][]): Input {
  return {
    dateSystem: 1900,
    unmodelled: false,
    sheets: [
      {
        name: "test",
        arrays: [],
        followers: [],
        cells: [
          ["A11", "Arithmetic"],
          ["B11", "Example"],
          ["C11", 7],
          ["D11", { formula: "E11+4", cached: 7 }],
          ["E11", 3],
          ...extras,
        ],
      },
      { name: "Spare", arrays: [], followers: [], cells: [] },
    ],
  };
}
function check(
  first = data(),
  second = data(),
  row: Scenario = target,
  layout = "multisheet",
) {
  return inspectPair(layout, first, second, [row]).cases[0];
}
function replace(source: Input, ref: string, value: StoredValue) {
  source.sheets[0].cells.find((c) => c[0] === ref)![1] = value;
  return source;
}
it("separates an authored literal, the old cache, typed Excel and both cache-free calculations", () => {
  const prior = replace(data(), "D11", { formula: "E11+4", cached: "7" });
  expect(check(prior)).toEqual({
    source: "literal",
    array: "none",
    inputs: "same",
    formula: "same",
    literal: "exact",
    history: "type",
    excel: "exact",
    native: "exact",
    converted: "exact",
    convertedExcel: "exact",
  });
  const historical = check(prior, data(), target, "cache");
  expect(historical).toMatchObject({
    source: "cache",
    literal: "none",
    history: "type",
    excel: "type",
    native: "type",
    converted: "type",
    convertedExcel: "exact",
  });
  const changed = replace(data(), "C11", 12);
  expect(check(changed, changed)).toMatchObject({
    history: "exact",
    excel: "value",
    native: "value",
    converted: "value",
    convertedExcel: "exact",
  });
  expect(check(changed)).toMatchObject({
    literal: "value",
    inputs: "changed",
    native: "value",
    converted: "unverified",
  });
  const poisoned = replace(data(), "D11", { formula: "E11+4", cached: 99 });
  expect(check(poisoned, poisoned)).toMatchObject({
    history: "unverified",
    excel: "unverified",
    native: "exact",
    converted: "exact",
    convertedExcel: "unverified",
  });
});

it("distinguishes changing the target, changing another input and unmodelled context", () => {
  for (const changed of [
    replace(data(), "E11", "3"),
    { ...data(), dateSystem: 1904 as const },
    { ...data(), sheets: data().sheets.reverse() },
    data(["F2", { formula: "3" }]),
  ]) {
    expect(check(data(), changed)).toMatchObject({
      formula: "same",
      inputs: "changed",
    });
  }
  expect(check(data(), { ...data(), unmodelled: true })).toMatchObject({
    formula: "same",
    inputs: "uncertain",
  });
  expect(
    check(data(), replace(data(), "D11", { formula: "7", cached: 7 })),
  ).toMatchObject({ formula: "changed", inputs: "changed" });
  const missing = replace(data(), "D11", 7);
  expect(check(missing, missing)).toMatchObject({
    source: "missing",
    formula: "missing",
    native: "unverified",
    converted: "unverified",
    excel: "unverified",
  });
  const extra = data(["F2", { formula: "TRUE()" }], ["F3", { formula: "3" }]);
  const skip = { ...target, id: "extra", ref: "F2", skip: "excluded" };
  expect(inspectPair("cache", extra, extra, [target, skip])).toMatchObject({
    extra: 1,
    cases: [{ source: "cache" }],
  });
});

it("protects the source's row convention, helper roles and matrix boundaries", () => {
  const evalBook = data(
    ["B23", "Addition"],
    ["H23", { formula: "1+2", cached: 3 }],
    ["H24", 3],
    ["C23", { formula: "3", cached: 3 }],
  );
  const evalRow = { ...target, excelValue: 3, ref: "H23" };
  expect(check(evalBook, evalBook, evalRow, "eval")).toMatchObject({
    source: "literal",
    native: "exact",
  });
  expect(
    check(evalBook, evalBook, { ...evalRow, ref: "C23" }, "eval").source,
  ).toBe("layout");
  expect(
    check(replace(data(), "C11", { formula: "E11+4", cached: 7 })).source,
  ).toBe("computed");
  expect(check(replace(data(), "A11", true)).source).toBe("layout");
  const matrix = data(
    ["A2", "Matrix"],
    ["H2", { formula: "3", cached: 3 }],
    ["K2", 3],
  );
  const saved = structuredClone(matrix);
  saved.sheets[0].arrays = ["H2:J4"];
  expect(
    check(matrix, saved, { ...evalRow, ref: "H2" }, "matrix"),
  ).toMatchObject({
    source: "literal",
    array: "multi",
    literal: "exact",
    inputs: "changed",
    native: "array",
    converted: "array",
    history: "array",
  });
});

it("retains disagreements without equating a missing answer, blank text or two blocked owners", () => {
  const issue = { error: "#NUM!" };
  const power = replace(replace(data(), "C11", 1), "D11", {
    formula: "0^0",
    cached: 1,
  });
  const excel = replace(structuredClone(power), "D11", {
    formula: "0^0",
    cached: issue,
  });
  expect(check(power, excel, { ...target, excelValue: "#NUM!" })).toMatchObject(
    {
      excel: "type",
      history: "type",
      native: "type",
      converted: "type",
      convertedExcel: "exact",
    },
  );
  const text = replace(structuredClone(power), "C11", "#NUM!");
  expect(
    check(
      text,
      replace(structuredClone(text), "D11", { formula: "0^0", cached: issue }),
      { ...target, excelValue: "#NUM!" },
    ),
  ).toMatchObject({ literal: "exact", excel: "type" });
  const noCache = replace(data(), "D11", { formula: '""' });
  expect(
    check(noCache, noCache, { ...target, excelValue: "" }, "cache"),
  ).toMatchObject({
    source: "missing",
    history: "unverified",
    convertedExcel: "unverified",
  });
  const empty = replace(replace(data(), "C11", ""), "D11", {
    formula: '""',
    cached: "",
  });
  expect(check(empty, empty, { ...target, excelValue: "" })).toMatchObject({
    literal: "exact",
    excel: "exact",
    native: "exact",
  });
  const bad = replace(data(), "D11", { formula: "TODAY()", cached: 7 });
  expect(check(bad, bad)).toMatchObject({
    native: "unsupported",
    converted: "unsupported",
    convertedExcel: "unsupported",
  });
});

it("retains a single-cell array's historical differences and authored answer independently of engine support", () => {
  const past = data();
  past.sheets[0].arrays = ["D11:D11"];
  const saved = replace(structuredClone(past), "D11", {
    formula: "E11+4",
    cached: 9,
  });
  saved.sheets[0].arrays = ["D11"];
  for (const layout of ["cache", "multisheet"]) {
    expect(
      check(past, saved, { ...target, excelValue: 9 }, layout),
    ).toMatchObject({
      source: layout === "cache" ? "cache" : "literal",
      array: "single",
      literal: layout === "cache" ? "none" : "exact",
      history: "value",
      excel: "value",
      native: "array",
      converted: "array",
      convertedExcel: "array",
    });
  }
});

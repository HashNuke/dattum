import { expect, it } from "vitest";
import {
  columnName,
  copyFormula,
  highlightFormula,
  inspectExpression,
  parseFormula,
} from "@dattum/formulas";
import { parseReference, resolve } from "@dattum/formulas/operations";
import * as core from "@dattum/core";

it("shares the formula grammar with existing core consumers", () => {
  expect(core.parseFormula).toBe(parseFormula);
  expect(core.copyFormula).toBe(copyFormula);
  expect(core.highlightFormula).toBe(highlightFormula);
  expect(core.inspectExpression).toBe(inspectExpression);
  expect(core.columnName).toBe(columnName);
  expect(columnName(16383)).toBe("XFD");
  expect(columnName(26)).toBe("AA");
});

it("uses the same absolute axes for highlighting, copying and sheet resolution", () => {
  const text = "SUM('Unit sales'!$C2:D$5)";
  const ref = parseFormula(text).references[0];
  expect(copyFormula(text, { row: 1, column: 2 })).toBe(
    "SUM('Unit sales'!$C3:F$5)",
  );
  expect(ref.first).toMatchObject({
    column: 2,
    row: 1,
    fixedColumn: true,
    fixedRow: false,
  });
  expect(
    highlightFormula({ draft: "=" + text, formulaDraft: true }).some(
      (token) => token.kind === "reference",
    ),
  ).toBe(true);
  const target = parseReference("'Unit sales'!$C2:D$5");
  expect(
    resolve({ sheets: [{ id: "s", name: "UNIT SALES" }] }, "x", target!),
  ).toEqual({
    sheetId: "s",
    top: 1,
    bottom: 4,
    left: 2,
    right: 3,
  });
  expect(parseReference("B2+1")).toBeUndefined();
  expect(parseReference("")).toBeUndefined();
  expect(parseReference("XFE1")).toBeUndefined();
});

it("keeps literal text separate from formulas and marks caches as unverified or stale", () => {
  expect(inspectExpression("=1+2", 1)).toEqual({
    kind: "literal",
    value: "=1+2",
  });
  const stored = { formula: "1+2", cached: 9 };
  expect(inspectExpression(stored, 0)).toMatchObject({ cache: "unverified" });
  expect(inspectExpression(stored, 1)).toMatchObject({ cache: "stale" });
  expect(parseFormula("XLOOKUP(A1,A:A,B:B)").problem).toBe("unsupported");
});

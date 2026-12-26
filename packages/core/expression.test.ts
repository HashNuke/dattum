import { it, expect } from "vitest";
import { parseFormula, inspectExpression } from "./src/index.js";
it("preserves spans, anchors and repeated references while ignoring quoted text", () => {
  const source = ` IF(A1="B5""text", 'Jo''s Sales'!$B5:B$10, SUM(B:B,$2:$5,B5,B5)) `;
  const parsed = parseFormula(source);
  expect(parsed.source).toBe(source);
  expect(parsed.problem).toBeUndefined();
  expect(parsed.references.map((r) => source.slice(r.start, r.end))).toEqual([
    "A1",
    "'Jo''s Sales'!$B5:B$10",
    "B:B",
    "$2:$5",
    "B5",
    "B5",
  ]);
  expect(parsed.references[1]).toMatchObject({
    sheet: "Jo's Sales",
    first: { row: 4, column: 1, fixedColumn: true, fixedRow: false },
    last: { row: 9, column: 1, fixedRow: true, fixedColumn: false },
  });
  expect(parsed.references[2].first.row).toBeUndefined();
  expect(parsed.references[3].first.column).toBeUndefined();
  expect(parsed.tree).toMatchObject({ kind: "call", name: "IF" });
});
it("implements unary minus before left-associative powers, percent, multiplication and comparison", () => {
  expect(parseFormula("-2^2^3*5%>=1E-2").tree).toMatchObject({
    op: ">=",
    right: { value: 0.01 },
    left: {
      op: "*",
      left: { op: "^", left: { op: "^", left: { op: "-" } } },
      right: { op: "%" },
    },
  });
  expect(parseFormula("SUM(1,#DIV/0!,FALSE)").tree).toMatchObject({
    args: [{ value: 1 }, { value: { error: "#DIV/0!" } }, { value: false }],
  });
});
it("keeps unsupported sources intact without treating partial parses as complete", () => {
  const parsed = parseFormula("_xlfn.FILTER(A1:B5,B1:B5)");
  expect(parsed.problem).toBe("unsupported");
  expect(parsed.references).toHaveLength(2);
  for (const source of [
    "[file]A!B5",
    "1+",
    "XFE1",
    "A1048577",
    "A0",
    "B5#",
    "1 A1",
    "A1:B",
    "'unterminated",
    "1e999",
    "=1",
    "SUM(,)",
    "SUM()",
  ]) {
    const p = parseFormula(source);
    expect(p.source).toBe(source);
    expect(p.problem, source).toBeDefined();
  }
  for (const source of [
    "(".repeat(700) + "1" + ")".repeat(700),
    "1+".repeat(2000) + "1",
    " ".repeat(8193),
  ]) {
    expect(parseFormula(source).problem).toBe("limit");
  }
});
it("separates cache status and literal equals text", () => {
  expect(inspectExpression("=B2*2", 0)).toEqual({
    kind: "literal",
    value: "=B2*2",
  });
  expect(inspectExpression({ formula: "B2*2", cached: 0 }, 0)).toMatchObject({
    kind: "formula",
    cache: "unverified",
    cached: 0,
  });
  expect(
    inspectExpression({ formula: "B2*2", cached: false }, 1),
  ).toMatchObject({ cache: "stale", cached: false });
  expect(inspectExpression({ formula: "UNKNOWN(A1)" }, 0)).toMatchObject({
    cache: "missing",
    expression: { problem: "unsupported" },
  });
});
it("retains static occurrences beside unsupported zero-argument calls", () => {
  const parsed = parseFormula("A1+NOW()+C3");
  expect(parsed.problem).toBe("unsupported");
  expect(parsed.references).toHaveLength(2);
});

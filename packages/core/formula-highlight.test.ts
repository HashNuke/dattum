import { expect, it } from "vitest";
import { highlightFormula, parseFormula } from "./src/index.js";

function parts(draft: string, sheet?: string) {
  const tokens = highlightFormula({ draft, formulaDraft: true }, sheet);
  let last = 0;
  for (const t of tokens) {
    expect(t.start).toBe(last);
    expect(t.end).toBeGreaterThan(t.start);
    expect(Object.isFrozen(t)).toBe(true);
    last = t.end;
  }
  expect(last).toBe(draft.length);
  expect(Object.isFrozen(tokens)).toBe(true);
  return tokens.map((t) => ({ ...t, text: draft.slice(t.start, t.end) }));
}

it("preserves source offsets and distinguishes functions, literals and references without evaluation", () => {
  const a = parts(
    '=  IF(\n$A1>=1.2E-3, "hi ""A2"" 🎉", SUM(B1 : B4))+TRUE&#N/A',
  );
  expect(
    a.filter((t) => t.kind !== "plain").map((t) => [t.kind, t.text]),
  ).toEqual([
    ["operator", "="],
    ["function", "IF"],
    ["operator", "("],
    ["reference", "$A1"],
    ["operator", ">="],
    ["number", "1.2E-3"],
    ["operator", ","],
    ["string", '"hi ""A2"" 🎉"'],
    ["operator", ","],
    ["function", "SUM"],
    ["operator", "("],
    ["reference", "B1 : B4"],
    ["operator", ")"],
    ["operator", ")"],
    ["operator", "+"],
    ["boolean", "TRUE"],
    ["operator", "&"],
    ["error", "#N/A"],
  ]);
  expect(a.find((t) => t.kind === "reference")?.start).toBe(7);
});
it("reuses colors across case, anchors, current sheet, escaped names and reversed ranges", () => {
  const refs = parts(
    "=A1+$a$1+Sales!A1+'sales'!A1+'O''Neil'!A1+'O''neil'!$A1+B2:A1+$A$1:B2+B1:A2+1:2+C:C",
    "Sales",
  ).filter((t) => t.kind === "reference");
  expect(refs.map((t) => t.color)).toEqual([0, 0, 0, 0, 1, 1, 2, 2, 2, 3, 4]);
  expect(
    parts("=A1+B2+C3+D4+E5+F6+G7+A1")
      .filter((t) => t.kind === "reference")
      .map((t) => t.color),
  ).toEqual([0, 1, 2, 3, 4, 5, 0, 0]);
});
it("keeps complete references during incomplete input without coloring a quoted address or invalid name", () => {
  for (const draft of [
    "=A1+SU",
    "=A1+\n",
    "=A1+XFE1",
    "=A1+A1048577",
    "=A1+Sheet1!",
    '=A1+"ignore B2',
    "=A1+'Sheet B2",
    "=A1+{B2}",
    "=A1+FOO",
    "=A1:",
  ]) {
    const spans = parts(draft);
    expect(
      spans.filter((t) => t.kind === "reference").map((t) => t.text),
      draft,
    ).toEqual(["A1"]);
  }
  expect(parts("=LOG10(A1").map((t) => t.kind)).toEqual([
    "operator",
    "function",
    "operator",
    "reference",
  ]);
  expect(parts("=SUM( A:A,\n").at(-1)?.text).toBe("\n");
  expect(parseFormula("A1+{B2}").problem).toBe("syntax");
  expect(parseFormula("A1:").problem).toBe("syntax");
});
it("uses the current field intent and falls back to native text outside the parser budgets", () => {
  expect(highlightFormula({ draft: "=A1", formulaDraft: false })).toEqual([]);
  expect(highlightFormula({ draft: "123", formulaDraft: true })).toEqual([]);
  expect(
    highlightFormula({ draft: "=" + "1".repeat(8193), formulaDraft: true }),
  ).toEqual([]);
  expect(
    highlightFormula({ draft: "=" + "1+".repeat(1025), formulaDraft: true }),
  ).toEqual([]);
  expect(parts("=" + " ".repeat(8190) + "C1").at(-1)?.text).toBe("C1");
  expect(parts("=")).toHaveLength(1);
});
it("preserves the first endpoint while typing the second in a range", () => {
  for (const a of ["A1", "'Other sheet'!$A1"]) {
    for (const b of ["B", "B$", "$", "B0", "XFE1"]) {
      const spans = parts("=SUM(" + a + ":" + b);
      expect(
        spans.filter((t) => t.kind === "reference").map((t) => t.text),
      ).toEqual([a]);
      expect(parseFormula("SUM(" + a + ":" + b + ")").problem).toBe("syntax");
    }
  }
});

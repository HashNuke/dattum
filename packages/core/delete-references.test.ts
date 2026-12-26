import { expect, it } from "vitest";
import {
  createWorkbook,
  copyFormula,
  createCalculation,
  createWorkbookEditor,
} from "./src/index.js";
import {
  deleteReferences,
  survivingSpan,
  type LineDeletion,
} from "./src/delete-references.js";

const book = createWorkbook([
  { id: "s", name: "Sales 1" },
  { id: "r", name: "Report" },
]);
const rows: LineDeletion = { sheetId: "s", axis: "row", start: 1, count: 2 };
const cols: LineDeletion = { ...rows, axis: "column" };
function adjust(source: string, lines = rows, sheetId = "s") {
  return deleteReferences(book, sheetId, source, lines);
}

it("matches enumeration for every small range and deletion in either direction", () => {
  for (let axis = 1; axis <= 7; axis++) {
    for (let start = 0; start < axis; start++)
      for (let count = 1; count <= axis - start; count++)
        for (let first = 0; first < axis; first++)
          for (let last = 0; last < axis; last++) {
            const values = Array.from(
              { length: Math.abs(last - first) + 1 },
              (_, i) => first + i * Math.sign(last - first),
            )
              .filter((i) => i < start || i >= start + count)
              .map((i) => (i < start ? i : i - count));
            expect(survivingSpan(first, last, { start, count })).toEqual(
              values.length ? [values[0], values.at(-1)] : undefined,
            );
          }
  }
});
it.each([
  ["SUM(C1:C5)", "SUM(C1:C3)"],
  ["SUM(C5:C1)", "SUM(C3:C1)"],
  ["SUM(C1:C2)", "SUM(C1:C1)"],
  ["SUM(C3:C5)", "SUM(C2:C3)"],
  ["SUM(C2:C3)", "SUM(#REF!)"],
  ["SUM(C3:C2)", "SUM(#REF!)"],
  ["SUM($D$6:A2)", "SUM($D$4:A2)"],
  ["SUM($D$2:A5)", "SUM($D$2:A3)"],
  ["SUM($D$5:A3)", "SUM($D$3:A2)"],
  ["SUM(A4:B4)", "SUM(A2:B2)"],
  ["SUM(1:$4)", "SUM(1:$2)"],
  ["SUM($5:3)", "SUM($3:2)"],
  ["SUM(A1:A1048576)", "SUM(A1:A1048574)"],
  ["SUM(C:C)", "SUM(C:C)"],
  ["$C1+C$4+$C$5", "$C1+C$2+$C$3"],
  ["$C$2+1", "#REF!+1"],
  ['IF(C2=1,"C2",INDIRECT("C4"))', 'IF(#REF!=1,"C2",INDIRECT("C4"))'],
  ["#REF!+c1+C4", "#REF!+c1+C2"],
  ["Report!C2+'Sales 1'!C3+C4", "Report!C2+#REF!+C2"],
])("shrinks or removes %s on row deletion", (source, want) => {
  expect(adjust(source).source).toBe(want);
});
it("changes only references into the affected sheet and preserves qualified anchors", () => {
  expect(adjust("C2+'sALes 1'!$D$4+'Sales 1'!C3", rows, "r").source).toBe(
    "C2+'sALes 1'!$D$2+#REF!",
  );
  expect(adjust("SUM($E:B)+$D4+A$3+SUM(1:5)", cols).source).toBe(
    "SUM($C:B)+$B4+A$3+SUM(1:5)",
  );
  expect(adjust("SUM($C:B)+B4", cols)).toMatchObject({
    source: "SUM(#REF!)+#REF!",
    broken: 2,
  });
  expect(adjust("SUM(A1:B4)", cols).source).toBe("SUM(A1:A4)");
});
it("keeps unchanged whole-axis reads visible in the review and rejects unknown references", () => {
  expect(adjust("SUM(C:C)")).toMatchObject({
    source: "SUM(C:C)",
    affected: true,
    broken: 0,
  });
  expect(adjust("C1")).toMatchObject({ affected: false, broken: 0 });
  expect(
    adjust("SUM(C:C)+SUM(1:1048576)+A1", { ...rows, start: 0, count: 1048576 })
      .source,
  ).toBe("SUM(C:C)+SUM(#REF!)+#REF!");
  expect(
    adjust("XFD1+SUM(1:3)+SUM(A:XFD)", { ...cols, start: 16383, count: 1 })
      .source,
  ).toBe("#REF!+SUM(1:3)+SUM(A:XFC)");
  expect(() => adjust("Missing!C4")).toThrow(/unresolved/i);
  expect(() => adjust("Unknown(C1)")).toThrow(/unsupported/i);
  expect(() => adjust("C1+")).toThrow(/unsupported/i);
});
it("supports copying, evaluating and rewriting a source that already lost a reference", () => {
  const source = adjust("C2+C4").source;
  expect(copyFormula(source, { row: 2, column: 1 })).toBe("#REF!+D4");
  expect(adjust(source).source).toBe("#REF!+#REF!");
  const editor = createWorkbookEditor(
    createWorkbook([
      {
        name: "Sales",
        id: "s",
        cells: [
          { row: 0, column: 0, value: { formula: source } },
          { row: 1, column: 0, value: { formula: "SUM(#REF!)" } },
        ],
      },
    ]),
  );
  const calc = createCalculation(editor);
  for (const row of [0, 1])
    expect(calc.read({ sheetId: "s", row, column: 0 })).toEqual({
      error: "#REF!",
    });
  editor.commitReferences(
    editor.previewReferences({
      kind: "insert",
      axis: "row",
      sheetId: "s",
      before: 1,
      revision: 0,
    }).token,
  );
  expect(calc.read({ sheetId: "s", row: 0, column: 0 })).toEqual({
    error: "#REF!",
  });
  calc.dispose();
});

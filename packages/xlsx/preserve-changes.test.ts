import { readFileSync } from "node:fs";
import { decodeXlsx } from "./src/import.js";
import { expect, it } from "vitest";
import {
  createWorkbook,
  createWorkbookEditor,
  type Workbook,
  type StoredCell,
} from "@dattum/core";
import { preservedChanges } from "./src/preserve-changes.js";

const cells: StoredCell[] = [
  { row: 0, column: 0, value: "Coffee" },
  { row: 0, column: 1, value: 5 },
  { row: 0, column: 2, value: { formula: "B1*2", cached: 10 } },
  { row: 0, column: 3, value: true },
  { row: 0, column: 4, value: 0.125 },
  { row: 1048575, column: 16383, value: 1 },
];
function make(rows: StoredCell[] = cells) {
  return createWorkbook([
    { id: "s", name: "Orders", cells: rows },
    { id: "t", name: "Totals", cells: [{ row: 0, column: 1, value: 5 }] },
  ]);
}
const input = make();
it("compares committed values by sheet and coordinate, including sparse boundaries", () => {
  const editor = createWorkbookEditor(input);
  const at = { sheetId: "s", row: 0 };
  editor.apply(0, [
    { ...at, column: 1, value: 8 },
    { ...at, column: 3, value: false },
    { ...at, column: 4, value: 0.25 },
    { ...at, row: 1048575, column: 16383, value: -2 },
    { ...at, sheetId: "t", column: 1, value: 0 },
  ]);
  const expected = new Map([
    [
      "s",
      new Map<string, number | boolean>([
        ["B1", 8],
        ["D1", false],
        ["E1", 0.25],
        ["XFD1048576", -2],
      ]),
    ],
    ["t", new Map([["B1", 0]])],
  ]);
  const compare = () =>
    preservedChanges(input, structuredClone(editor.getWorkbook()));
  expect(compare()).toEqual(expected);
  editor.undo();
  expect(compare()).toEqual(new Map());
  editor.redo();
  expect(compare()).toEqual(expected);
});
it("compares formula source independently of the editor's saved results", () => {
  const uncached = make(
    cells.map((c, i) => (i === 2 ? { ...c, value: { formula: "B1*2" } } : c)),
  );
  expect(preservedChanges(input, uncached)).toEqual(new Map());
});
it.each([
  ["insert", make([...cells, { row: 10, column: 1, value: 8 }])],
  ["clear", make(cells.filter((_c, i) => i !== 3))],
  ["relocate", make(cells.map((c, i) => (i === 1 ? { ...c, row: 9 } : c)))],
  [
    "change a type",
    make(cells.map((c, i) => (i === 1 ? { ...c, value: "8" } : c))),
  ],
  [
    "change formula",
    make(
      cells.map((c, i) => (i === 2 ? { ...c, value: { formula: "B1+2" } } : c)),
    ),
  ],
  ["change time basis", { ...input, dateSystem: 1904 }],
  ["change sheet order", { ...input, sheets: [...input.sheets].reverse() }],
  [
    "change a sheet name",
    {
      ...input,
      sheets: [{ ...input.sheets[0], name: "New" }, input.sheets[1]],
    },
  ],
  ["invent a workbook field", { ...input, futureFeature: true }],
  [
    "invent layout",
    {
      ...input,
      layout: [{ kind: "width", sheetId: "s", column: 0, pixels: 90 }],
    },
  ],
] as const)("refuses to omit an edit that would %s", (_reason, book) => {
  expect(preservedChanges(input, book as Workbook)).toBeUndefined();
});
it("rejects a mixed batch even after seeing a permitted edit", () => {
  const edited = make(
    cells.map((c, i) =>
      i === 1 ? { ...c, value: 8 } : i === 4 ? { ...c, value: "yes" } : c,
    ),
  );
  expect(preservedChanges(input, edited)).toBeUndefined();
});
it("checks actual coordinate ownership, dimensions and numeric limits", () => {
  const bad = structuredClone(input);
  Object.assign(bad.sheets[0].blocks[0][0], { 1: Infinity });
  expect(preservedChanges(input, bad)).toBeUndefined();
  Object.assign(bad.sheets[0].blocks[0][0], { 1: 8 });
  Object.assign(bad.sheets[0].blocks, { 1: { 0: { 1: 9 } } });
  expect(preservedChanges(input, bad)).toBeUndefined();
  Reflect.deleteProperty(bad.sheets[0].blocks, "1");
  Object.assign(bad.sheets[0], { rows: 10 });
  expect(preservedChanges(input, bad)).toBeUndefined();
});
it("preserves imported display runs and refuses discarded formatting", () => {
  const area = { sheetId: "s", row: 0, column: 4, rows: 1, columns: 1 };
  const styled = createWorkbook([{ id: "s", name: "Orders", cells }], 1900, [
    { ...area, code: "0.00%" },
  ]);
  const change = structuredClone(styled);
  Object.assign(change.sheets[0].blocks[0][0], { 4: 0.25 });
  expect(preservedChanges(styled, change)).toEqual(
    new Map([["s", new Map([["E1", 0.25]])]]),
  );
  expect(
    preservedChanges(styled, { ...change, formats: [{ ...area, code: "0%" }] }),
  ).toBeUndefined();
  expect(
    preservedChanges(styled, { ...change, formats: undefined }),
  ).toBeUndefined();
});
it("refuses a coordinate recorded in the wrong sparse block, even with no change in cell count", () => {
  const bad = structuredClone(input);
  const blocks = bad.sheets[0].blocks;
  Object.assign(blocks, { 1: blocks[0] });
  Reflect.deleteProperty(blocks, "0");
  expect(preservedChanges(input, bad)).toBeUndefined();
});
it("restores eligibility after undoing an imported workbook layout change", async () => {
  const { workbook } = await decodeXlsx(
    new Uint8Array(
      readFileSync(new URL("./fixtures/dialect-strict.xlsx", import.meta.url)),
    ),
  );
  const editor = createWorkbookEditor(structuredClone(workbook));
  const compare = () => preservedChanges(workbook, editor.getWorkbook());
  const sheetId = workbook.sheets[0].id;
  editor.apply(0, [{ sheetId, row: 0, column: 1, value: 8 }]);
  editor.applyLayout(1, [{ kind: "width", sheetId, column: 0, pixels: 90 }]);
  expect(compare()).toBeUndefined();
  editor.undo();
  expect(compare()).toEqual(new Map([[sheetId, new Map([["B1", 8]])]]));
  editor.undo();
  expect(compare()).toEqual(new Map());
});
it("matches genuinely empty feature lists with absent fields", () => {
  expect(
    preservedChanges(input, {
      ...input,
      formats: [],
      tables: [],
      layout: [],
      conditions: [],
    }),
  ).toEqual(new Map());
  expect(
    preservedChanges(input, {
      ...input,
      conditions: [
        {
          row: 0,
          column: 0,
          rows: 1,
          columns: 1,
          sheetId: "s",
          expression: "A1>0",
          appearance: { bold: true },
        },
      ],
    }),
  ).toBeUndefined();
});

it("reports existing text changes separately from storage eligibility", () => {
  const target = make([{ ...cells[0], value: "Tea" }, ...cells.slice(1)]);
  expect(preservedChanges(input, target)).toEqual(
    new Map([["s", new Map([["A1", "Tea"]])]]),
  );
});

it.each([false, true])(
  "points to a cleared text cell with a later match %s",
  (later) => {
    const old = make(later ? cells : cells.slice(0, 1));
    const next = make(later ? cells.slice(1) : []);
    const issues: unknown[] = [];
    expect(
      preservedChanges(old, next, (issue) => issues.push(issue)),
    ).toBeUndefined();
    expect(issues).toEqual([
      { sheetIndex: 0, row: 0, column: 0, kind: "empty" },
    ]);
  },
);
it("does not blame a text cell for a new cell before it", () => {
  const text: StoredCell = { row: 0, column: 1, value: "Tea" };
  const issues: unknown[] = [];
  expect(
    preservedChanges(make([text]), make([cells[0], text]), (issue) =>
      issues.push(issue),
    ),
  ).toBeUndefined();
  expect(issues).toEqual([]);
});

it("refuses a restored visibility history even if every worksheet is visible", () => {
  const snapshot = createWorkbookEditor({
    ...input,
    revision: 2,
    contentRevision: 0,
  }).getWorkbook();
  expect(preservedChanges(input, snapshot)).toBeUndefined();
});

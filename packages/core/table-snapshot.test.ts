import { expect, it, vi } from "vitest";
import { createFormulaReader } from "@dattum/formulas";
import {
  buildPivot,
  createTableSource,
  createWorkbook,
  createWorkbookEditor,
  readTableSnapshot,
  readStoredCell,
  withImportedTable,
  type StoredValue,
} from "./src/index.js";

vi.mock("@dattum/formulas", async (importOriginal) => {
  const formulas = await importOriginal<typeof import("@dattum/formulas")>();
  return {
    ...formulas,
    createFormulaReader: vi.fn(
      (source: Parameters<typeof createFormulaReader>[0]) => {
        const reader = formulas.createFormulaReader(source);
        return { ...reader, dispose: vi.fn(reader.dispose) };
      },
    ),
  };
});

function sample(
  amount: StoredValue = { formula: "SUM(Prices!A1:A65536)", cached: 999 },
) {
  const values = [
    ["Region", "Product", "Amount"],
    ["West", "Tea", amount],
    ["East", "Coffee", { formula: "C2*2" }],
  ];
  return withImportedTable(
    createWorkbook([
      {
        id: "sales",
        name: "Sales",
        cells: values.flatMap((cells, row) =>
          cells.map((value, column) => ({ row, column, value })),
        ),
      },
      {
        id: "p",
        name: "Prices",
        visibility: "hidden",
        cells: [
          { row: 0, column: 0, value: 3 },
          { row: 65535, column: 0, value: 4 },
        ],
      },
    ]),
    {
      name: "SalesData",
      sheetId: "sales",
      row: 0,
      column: 0,
      rows: 3,
      columns: 3,
    },
  );
}

it.each([
  [0, 0],
  [1, 1],
  [9, 9],
  [9, 3],
])(
  "matches the live table and pivot at revision %i and content revision %i",
  (revision, contentRevision) => {
    const book = { ...sample(), revision, contentRevision };
    const before = structuredClone(book);
    const live = createTableSource(createWorkbookEditor(book), "SalesData");
    try {
      const table = readTableSnapshot(book, "salesdata");
      const expected = live.read();
      expect(table).toStrictEqual(expected);
      expect(table.revision).toBe(revision);
      expect(table.records).toEqual([
        { id: "SalesData:0:1", row: 1, values: ["West", "Tea", 7] },
        { id: "SalesData:0:2", row: 2, values: ["East", "Coffee", 14] },
      ]);
      expect(Object.isFrozen(table)).toBe(true);
      expect(Object.isFrozen(table.records[0].values)).toBe(true);
      const spec = {
        row: "Region",
        column: "Product",
        value: "Amount",
        aggregate: "sum",
      } as const;
      const pivot = buildPivot(table, spec);
      expect(pivot).toStrictEqual(buildPivot(expected, spec));
      expect(pivot.total.value).toBe(21);
      expect(book).toStrictEqual(before);
    } finally {
      live.dispose();
    }
  },
);

it("calculates once per snapshot and keeps earlier reads independent of edits", () => {
  const editor = createWorkbookEditor(sample());
  const first = editor.getWorkbook();
  const prior = readTableSnapshot(first, "SalesData");
  editor.apply(0, [{ sheetId: "p", row: 0, column: 0, value: 6 }]);
  const next = readTableSnapshot(editor.getWorkbook(), "SalesData");
  expect(next.revision).toBe(1);
  expect(next.records[0].values[2]).toBe(10);
  expect(prior.records[0].values[2]).toBe(7);
  expect(readTableSnapshot(first, "SalesData")).toStrictEqual(prior);
  expect(readStoredCell(first.sheets[0], { row: 1, column: 2 })).toMatchObject({
    cached: 999,
  });
});

it("uses no subscription and disposes a single reader on success or failure", () => {
  const factory = vi.mocked(createFormulaReader);
  factory.mockClear();
  expect(() => readTableSnapshot(sample(), "Missing")).toThrow("Unknown table");
  expect(() =>
    readTableSnapshot({ ...sample(), revision: -1 }, "SalesData"),
  ).toThrow("Invalid revision");
  expect(factory).not.toHaveBeenCalled();
  readTableSnapshot(sample(), "SalesData");
  expect(() =>
    readTableSnapshot(sample({ formula: "1/0", cached: 2 }), "SalesData"),
  ).toThrow("Errored table cell");
  expect(factory).toHaveBeenCalledTimes(2);
  for (const [source] of factory.mock.calls) {
    expect(source).not.toHaveProperty("subscribe");
    expect(source).not.toHaveProperty("getSnapshot");
  }
  for (const result of factory.mock.results) {
    expect(result.type).toBe("return");
    if (result.type === "return")
      expect(result.value.dispose).toHaveBeenCalledOnce();
  }
});

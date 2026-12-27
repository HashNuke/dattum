import { expect, it, vi } from "vitest";
import {
  createWorkbook,
  readStoredCell,
  withImportedTable,
  type StoredValue,
  type Workbook,
} from "@dattum/core";
import { strFromU8, unzipSync } from "fflate";
import { salesTable } from "../../apps/playground/src/sales-table.js";
import { encodeXlsx } from "./src/export.js";
import { decodeXlsx } from "./src/import.js";
import { XlsxError } from "./src/job.js";
import { pivotParts } from "./src/pivot-parts.js";
import { tableSample } from "./table-sample.js";

vi.mock("./src/pivot-parts.js", { spy: true });
const access = { includeHiddenSheets: true, source: "new" } as const;
const name = "NotesCanary";
const text = "PrivateTag";
function hidden(
  value: StoredValue,
  visibility: "veryHidden" | "hidden" = "veryHidden",
) {
  return createWorkbook([
    { id: "main", name: "Main" },
    {
      id: "private",
      name,
      visibility,
      cells: [
        { row: 0, column: 0, value: text },
        { row: 1, column: 0, value },
      ],
    },
  ]);
}
function refuse(
  run: () => unknown,
  reason: RegExp,
  code: XlsxError["code"] = "unsupported",
) {
  let failure: unknown;
  try {
    run();
  } catch (e) {
    failure = e;
  }
  expect(failure).toBeInstanceOf(XlsxError);
  const error = failure as XlsxError;
  expect(error.code).toBe(code);
  expect(error.message).toMatch(reason);
  expect(error.message).not.toContain(name);
  expect(error.message).not.toContain(text);
}

for (const visibility of ["hidden", "veryHidden"] as const) {
  it.each(["data-only", "formatted"] as const)(
    "identifies an unsupported cell on a " +
      visibility +
      " tab in %s without exposing its name",
    (mode) => {
      for (const value of [
        { formula: text + "+A1" },
        { formula: "Main!A1+1" },
        { formula: "INDIRECT(A1)" },
        text + "x".repeat(32768),
      ])
        refuse(
          () =>
            encodeXlsx(
              hidden(value, visibility),
              mode,
              undefined,
              "strict",
              undefined,
              access,
            ),
          /A2 on a hidden worksheet/,
        );
    },
  );
}
it("keeps table and style failures typed and omits the hidden content", () => {
  const base = hidden(2);
  const target = { sheetId: "private", row: 0, column: 0, rows: 2, columns: 1 };
  const table = withImportedTable(base, {
    ...target,
    name: "Data_x0020_" + text,
  });
  const save = (book: Workbook) =>
    encodeXlsx(book, "formatted", undefined, "strict", undefined, access);
  refuse(() => save(table), /table/i);
  refuse(
    () =>
      encodeXlsx(
        table,
        "data-only",
        undefined,
        "transitional",
        undefined,
        access,
      ),
    /formatted/i,
  );
  refuse(
    () =>
      save({ ...base, formats: [{ ...target, code: "0.0%", rows: 500001 }] }),
    /format/i,
    "limit",
  );
  refuse(
    () =>
      save({ ...base, formats: [{ ...target, code: "0.0%", column: 16384 }] }),
    /format|workbook/i,
    "invalid",
  );
  refuse(
    () =>
      save({
        ...base,
        conditions: [
          { ...target, expression: "A1>1", appearance: { bold: true } },
        ],
      }),
    /conditional/i,
  );
});

it.each(["source", "destination", "unrelated"])(
  "rejects a hidden %s before attempting native report generation",
  (target) => {
    const model = salesTable();
    try {
      const sales = model.editor.getWorkbook();
      const extra = createWorkbook([{ id: "notes", name: "Notes" }]).sheets[0];
      const sheets = [...sales.sheets, extra].map((s, i) =>
        i === ["source", "destination", "unrelated"].indexOf(target)
          ? { ...s, name, visibility: "hidden" as const }
          : s,
      );
      const pivot = {
        source: "SalesData",
        sheetId: "summary",
        revision: sales.revision,
        definition: model.getSnapshot().pivot.definition,
      };
      vi.mocked(pivotParts).mockClear();
      refuse(
        () =>
          encodeXlsx(
            { ...sales, sheets },
            "formatted",
            pivot,
            "strict",
            undefined,
            access,
          ),
        /pivot/i,
      );
      expect(pivotParts).not.toHaveBeenCalled();
    } finally {
      model.dispose();
    }
  },
);

for (const dialect of ["strict", "transitional"] as const) {
  it(
    "preserves " + dialect + " hidden table products in source order",
    async () => {
      const base = tableSample();
      const [sales, stock] = base.sheets;
      const source = {
        ...base,
        sheets: [{ ...sales, visibility: "hidden" as const }, stock],
      };
      const bytes = encodeXlsx(
        source,
        "formatted",
        undefined,
        dialect,
        undefined,
        access,
      );
      const report = await decodeXlsx(bytes, true);
      expect(report.workbook.tables?.map((t) => t.name)).toEqual([
        "SalesData",
        "Inventory",
      ]);
      expect(report.workbook.tables?.[0].product).toEqual({
        field: "Amount",
        left: "Units",
        right: "Unit price",
      });
      expect(
        readStoredCell(report.workbook.sheets[0], { row: 5, column: 3 }),
      ).toEqual({ formula: "B6*C6" });
      expect(report.workbook.sheets[0].visibility).toBe("hidden");
    },
  );
  it(
    "keeps " +
      dialect +
      " errors, styled blanks, local formulas, widths and merges on a very hidden sheet",
    () => {
      const book = createWorkbook(
        [
          { id: "main", name: "Main" },
          {
            id: "private",
            name,
            visibility: "veryHidden",
            cells: [
              { row: 0, column: 0, value: 0.125 },
              { row: 0, column: 1, value: { error: "#DIV/0!" } },
              {
                row: 1,
                column: 0,
                value: { formula: "SUM($A$1:A1)", cached: 999 },
              },
            ],
          },
        ],
        1904,
        [
          {
            sheetId: "private",
            row: 0,
            column: 0,
            rows: 1,
            columns: 3,
            code: "0.0%",
          },
        ],
      );
      const source: Workbook = {
        ...book,
        layout: [
          {
            kind: "merge",
            sheetId: "private",
            row: 3,
            column: 0,
            rows: 1,
            columns: 2,
          },
          { kind: "width", sheetId: "private", column: 0, pixels: 120 },
        ],
      };
      for (const mode of ["formatted", "data-only"] as const) {
        const parts = unzipSync(
          encodeXlsx(source, mode, undefined, dialect, undefined, access),
        );
        const sheet = strFromU8(parts["xl/worksheets/sheet2.xml"]);
        expect(strFromU8(parts["xl/workbook.xml"])).toContain('date1904="1"');
        expect(sheet).toContain("<v>0.125</v>");
        expect(sheet).toContain('t="e"><v>#DIV/0!</v>');
        expect(sheet).toContain("<f>SUM($A$1:A1)</f></c>");
        expect(sheet.includes('<c r="C1" s=')).toBe(mode === "formatted");
        expect(sheet.includes('<mergeCell ref="A4:B4"')).toBe(
          mode === "formatted",
        );
        expect(sheet.includes("<cols>")).toBe(mode === "formatted");
      }
    },
  );
}

it.each(["\u0000", "\ud800"])(
  "types unsupported XML in sheet and table labels %#",
  (suffix) => {
    const label = name + suffix;
    const original = hidden(1);
    const [main, sheet] = original.sheets;
    const badName = { ...original, sheets: [main, { ...sheet, name: label }] };
    const book = createWorkbook([
      { id: "main", name: "Main" },
      {
        id: "private",
        name,
        visibility: "veryHidden",
        cells: [
          { row: 0, column: 0, value: text + suffix },
          { row: 1, column: 0, value: 1 },
        ],
      },
    ]);
    const table = withImportedTable(book, {
      sheetId: "private",
      row: 0,
      column: 0,
      rows: 2,
      columns: 1,
      name: "Details",
    });
    for (const dialect of ["strict", "transitional"] as const) {
      for (const mode of ["formatted", "data-only"] as const) {
        refuse(
          () =>
            encodeXlsx(badName, mode, undefined, dialect, undefined, access),
          /worksheet name/i,
        );
      }
      refuse(
        () =>
          encodeXlsx(table, "formatted", undefined, dialect, undefined, access),
        /table/i,
      );
    }
  },
);

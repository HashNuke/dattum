import { strFromU8, unzipSync } from "fflate";
import { expect, it } from "vitest";
import { createWorkbook } from "@dattum/core";
import { salesTable } from "../../apps/playground/src/sales-table.js";
import { encodeXlsx } from "./src/export.js";
import { hiddenOutputSample } from "./hidden-output-sample.js";

/** Only the intended worksheet headers may differ. The plain output is
 * an archive control. The expected coordinates come from the inputs. */
function checkParts(
  plain: Uint8Array,
  measured: Uint8Array,
  ranges: readonly (string | null)[],
) {
  const before = unzipSync(plain);
  const after = unzipSync(measured);
  expect(Object.keys(after)).toEqual(Object.keys(before));
  for (const [part, xml] of Object.entries(before)) {
    const sheet = /^xl\/worksheets\/sheet(\d+)\.xml$/.exec(part);
    if (!sheet) {
      expect(after[part], part).toEqual(xml);
      continue;
    }
    const original = strFromU8(xml);
    expect(original).not.toContain("<dimension");
    const ref = ranges[Number(sheet[1]) - 1];
    expect(ref, part).toBeDefined();
    const prefix = original.indexOf(">") + 1;
    expect(strFromU8(after[part]), part).toBe(
      original.slice(0, prefix) +
        (ref ? '<dimension ref="' + ref + '"/>' : "") +
        original.slice(prefix),
    );
  }
  expect(
    Object.keys(after).filter((k) => k.startsWith("xl/worksheets/sheet")),
  ).toHaveLength(ranges.length);
  return after;
}

for (const dialect of ["strict", "transitional"] as const) {
  for (const mode of ["data-only", "formatted"] as const) {
    it(`measures sparse ${mode} ${dialect} cells independently on each sheet`, () => {
      const book = createWorkbook([
        {
          id: "x",
          name: "Sparse",
          cells: [
            { row: 1, column: 5, value: { formula: "1+2" } },
            { row: 8, column: 1, value: false },
          ],
        },
        { id: "y", name: "Empty" },
        {
          id: "z",
          name: "Last",
          cells: [{ row: 1048575, column: 16383, value: 0 }],
        },
      ]);
      const file = (includeSheetDimensions?: boolean) =>
        encodeXlsx(book, mode, undefined, dialect, "x", {
          includeSheetDimensions,
        });
      const parts = checkParts(file(false), file(true), [
        "B2:F9",
        null,
        "XFD1048576",
      ]);
      const at = (n: number) =>
        strFromU8(parts["xl/worksheets/sheet" + n + ".xml"]);
      expect(at(1)).toContain('<c r="F2"><f>1+2</f></c>');
      expect(at(3).match(/<c /g)).toHaveLength(1);
      expect(at(3).length).toBeLessThan(400);
    });
    it(`measures hidden physical tabs in ${mode} ${dialect} when authorized`, () => {
      const book = hiddenOutputSample();
      const file = (includeSheetDimensions: boolean) =>
        encodeXlsx(book, mode, undefined, dialect, "13", {
          source: "new",
          includeHiddenSheets: true,
          includeSheetDimensions,
        });
      checkParts(file(false), file(true), ["A2:D2", "A2:D2", "A2:D2", "A2:D2"]);
    });
  }

  it(`counts only emitted blanks, omits uncertain ${dialect} sheets and ignores widths`, () => {
    const book = createWorkbook(
      ["Blank", "Row", "Column", "Merged", "Width", "OnlyStyled"].map(
        (name) => ({
          id: name,
          name,
          cells:
            name === "OnlyStyled" ? [] : [{ row: 2, column: 3, value: "D3" }],
        }),
      ),
      1900,
      [
        {
          sheetId: "Blank",
          row: 6,
          column: 1,
          rows: 1,
          columns: 1,
          code: "0.0%",
        },
        {
          sheetId: "Row",
          row: 6,
          column: 0,
          rows: 1,
          columns: 16384,
          code: "0.0%",
        },
        {
          sheetId: "Column",
          row: 0,
          column: 7,
          rows: 1048576,
          columns: 1,
          code: "0.0%",
        },
        {
          sheetId: "OnlyStyled",
          row: 6,
          column: 1,
          rows: 1,
          columns: 1,
          code: "0.0%",
        },
      ],
    );
    const layout = [
      {
        kind: "merge",
        sheetId: "Merged",
        row: 2,
        column: 3,
        rows: 1,
        columns: 2,
      },
      { kind: "width", sheetId: "Width", column: 7, pixels: 210 },
    ] as const;
    const file = (
      mode: "formatted" | "data-only",
      includeSheetDimensions: boolean,
    ) =>
      encodeXlsx({ ...book, layout }, mode, undefined, dialect, "Width", {
        includeSheetDimensions,
      });
    const formatted = checkParts(
      file("formatted", false),
      file("formatted", true),
      ["B3:D7", null, null, null, "D3", "B7"],
    );
    expect(strFromU8(formatted["xl/worksheets/sheet1.xml"])).toMatch(
      /<c r="B7" s="\d+"\/>/,
    );
    const plain = checkParts(
      file("data-only", false),
      file("data-only", true),
      ["D3", "D3", "D3", "D3", "D3", null],
    );
    expect(strFromU8(plain["xl/worksheets/sheet1.xml"])).not.toContain("B7");
  });

  it(`measures the final ${dialect} PivotTable sheet after replacement`, () => {
    const model = salesTable();
    const book = model.editor.getWorkbook();
    const pivot = {
      source: "SalesData",
      sheetId: "summary",
      revision: book.revision,
      definition: model.getSnapshot().pivot.definition,
    };
    expect(book.sheets[1].rows).toBe(0);
    const file = (includeSheetDimensions: boolean) =>
      encodeXlsx(book, "formatted", pivot, dialect, "summary", {
        includeSheetDimensions,
      });
    checkParts(file(false), file(true), ["A1:E5", "A1:D5"]);
  });
}

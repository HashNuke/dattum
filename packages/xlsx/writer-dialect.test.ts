import { expect, it } from "vitest";
import { strFromU8, unzipSync } from "fflate";
import { storedCells } from "@dattam/core";
import { encodeXlsx } from "./src/export.js";
import { decodeXlsx } from "./src/import.js";
import { writerSample } from "./writer-sample.js";
import { checkWriterDialect } from "./writer-contract.js";
import { salesTable } from "../../apps/playground/src/sales-table.js";

for (const epoch of [1900, 1904] as const) {
  const book = writerSample(epoch);
  it.each(["strict", "transitional"] as const)(
    "writes %s data-only cells in the " + epoch + " epoch",
    async (dialect) => {
      const bytes = encodeXlsx(book, "data-only", undefined, dialect);
      checkWriterDialect(bytes, dialect);
      const files = unzipSync(bytes);
      expect(files["xl/styles.xml"]).toBeUndefined();
      const sheet = strFromU8(files["xl/worksheets/sheet1.xml"]);
      expect(sheet).not.toContain('t="d"');
      expect(sheet).toContain("<f>$B1*2</f></c>");
      expect(sheet).toContain("<f>SUM($B$1:B1)</f></c>");
      expect(strFromU8(files["xl/workbook.xml"])).toContain(
        '<calcPr fullCalcOnLoad="1"/>',
      );
      const opened = await decodeXlsx(bytes);
      expect(opened.dialect).toBe(dialect);
      expect(opened.declaration).toBe(
        dialect === "strict" ? "strict" : "undeclared",
      );
      expect(opened.workbook.dateSystem).toBe(epoch);
      const base = await decodeXlsx(encodeXlsx(book));
      expect([...storedCells(opened.workbook.sheets[0])]).toEqual([
        ...storedCells(base.workbook.sheets[0]),
      ]);
      if (dialect === "transitional")
        expect(files).toEqual(unzipSync(encodeXlsx(book)));
    },
  );
}

it.each([null, "", false, "Strict", "transitional ", "toString", {}])(
  "rejects malformed writer dialect %j",
  (value) => {
    expect(() =>
      encodeXlsx(writerSample(1900), "data-only", undefined, value as never),
    ).toThrow(expect.objectContaining({ code: "invalid" }));
  },
);
it("refuses Strict nested objects until their writers are proven", () => {
  const model = salesTable(),
    book = model.editor.getWorkbook();
  const pivot = {
    source: "SalesData",
    sheetId: "summary",
    revision: book.revision,
    definition: model.getSnapshot().pivot.definition,
  };
  for (const fn of [
    () => encodeXlsx(book, "formatted", undefined, "strict"),
    () => encodeXlsx(book, "formatted", pivot, "strict"),
    () => encodeXlsx(writerSample(1900), "formatted", pivot, "strict"),
    () => encodeXlsx(book, "data-only", undefined, "strict"),
  ])
    expect(fn).toThrow(expect.objectContaining({ code: "unsupported" }));
});
it.each(["formatted ", null, false, "", "dataOnly"])(
  "rejects malformed export modes %j at serialization",
  (mode) => {
    for (const profile of ["strict", "transitional"] as const)
      expect(() =>
        encodeXlsx(writerSample(1900), mode as never, undefined, profile),
      ).toThrow(expect.objectContaining({ code: "invalid" }));
  },
);
for (const epoch of [1900, 1904] as const) {
  it.each(["strict", "transitional"] as const)(
    "keeps %s sheet formatting with " + epoch + " dates",
    async (dialect) => {
      const book = writerSample(epoch);
      const bytes = encodeXlsx(book, "formatted", undefined, dialect);
      checkWriterDialect(bytes, dialect);
      const files = unzipSync(bytes);
      const styles = strFromU8(files["xl/styles.xml"]);
      const strict = dialect === "strict";
      expect(styles).toContain(
        strict ? "<border><start/><end/>" : "<border><left/><right/>",
      );
      expect(styles).not.toMatch(strict ? /<(left|right)\b/ : /<(start|end)\b/);
      for (const side of strict
        ? ["start", "end", "top", "bottom"]
        : ["left", "right", "top", "bottom"])
        expect(styles).toContain(
          "<" + side + ' style="thin"><color rgb="FF2259AA"/></' + side + ">",
        );
      const sheet = strFromU8(files["xl/worksheets/sheet1.xml"]);
      expect(sheet).toContain('<mergeCell ref="A4:B4"/>');
      expect(sheet).toMatch(/<c r="E2" s="\d+"\/>/);
      expect(sheet).not.toContain('t="d"');
      expect(sheet).toContain("<f>$B1*2</f></c>");
      const opened = await decodeXlsx(bytes);
      expect(opened.dialect).toBe(dialect);
      expect(opened.workbook.dateSystem).toBe(epoch);
      expect(opened.workbook.formats).toEqual([
        { sheetId: "1", row: 0, column: 4, rows: 2, columns: 1, code: "0.0%" },
        {
          sheetId: "1",
          row: 2,
          column: 3,
          rows: 1,
          columns: 1,
          code: "yyyy-mm-dd",
        },
      ]);
      if (!strict)
        expect(files).toEqual(unzipSync(encodeXlsx(book, "formatted")));
    },
  );
}

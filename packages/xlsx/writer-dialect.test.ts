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
it("refuses Strict formatted output and nested objects until their writers are proven", () => {
  const model = salesTable(),
    book = model.editor.getWorkbook();
  const pivot = {
    source: "SalesData",
    sheetId: "summary",
    revision: book.revision,
    definition: model.getSnapshot().pivot.definition,
  };
  for (const fn of [
    () => encodeXlsx(writerSample(1900), "formatted", undefined, "strict"),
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

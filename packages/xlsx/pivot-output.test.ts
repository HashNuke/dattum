// @vitest-environment jsdom
import { strFromU8, unzipSync } from "fflate";
import { expect, it } from "vitest";
import { salesTable } from "../../apps/playground/src/sales-table.js";
import { encodeXlsx } from "./src/export.js";
import { checkWriterDialect } from "./writer-contract.js";

// Check field dictionaries, cache indexes and displayed cells without using
// Dattum's reader or recomputing the expected report with the pivot engine.
for (const dialect of ["strict", "transitional"] as const) {
  it(`writes the native sales hierarchy with a fresh ${dialect} cache`, () => {
    const model = salesTable();
    const book = model.editor.getWorkbook();
    const bytes = encodeXlsx(
      book,
      "formatted",
      {
        source: "SalesData",
        sheetId: "summary",
        revision: book.revision,
        definition: model.getSnapshot().pivot.definition,
      },
      dialect,
    );
    checkWriterDialect(bytes, dialect);
    const files = unzipSync(bytes);
    expect(Object.keys(files)).toHaveLength(15);
    const part = (name: string) => {
      const doc = new DOMParser().parseFromString(
        strFromU8(files["xl/" + name + ".xml"]),
        "application/xml",
      );
      expect(doc.querySelector("parsererror")).toBeNull();
      return doc;
    };
    const source = part("tables/table1").documentElement;
    expect(source.getAttribute("name")).toBe("SalesData");
    expect(source.getAttribute("ref")).toBe("A1:E5");
    const definition = part("pivotCache/pivotCacheDefinition1");
    const range = definition.querySelector("cacheSource > worksheetSource")!;
    expect(range.getAttribute("ref")).toBe("A1:E5");
    expect(range.getAttribute("sheet")).toBe("Sales");
    expect(definition.documentElement.getAttribute("recordCount")).toBe("4");
    const fields = [...definition.querySelectorAll("cacheField")];
    expect(fields.map((f) => f.getAttribute("name"))).toEqual([
      "Region",
      "Product",
      "Units",
      "Unit price",
      "Amount",
    ]);
    const dicts = fields.map((f) =>
      [...f.querySelector("sharedItems")!.children].map((t) =>
        t.localName === "n" ? Number(t.getAttribute("v")) : t.getAttribute("v"),
      ),
    );
    const rows = part("pivotCache/pivotCacheRecords1").querySelectorAll("r");
    const decoded = [...rows].map((r) =>
      [...r.children].map((x, i) => {
        expect(x.localName).toBe("x");
        expect(x.hasAttribute("v")).toBe(true);
        return dicts[i][Number(x.getAttribute("v"))];
      }),
    );
    expect(decoded).toEqual([
      ["East", "Tea", 2, 4.5, 9],
      ["East", "Coffee", 1, 6, 6],
      ["West", "Tea", 3, 4.5, 13.5],
      ["West", "Coffee", 2, 6, 12],
    ]);
    const report = part("pivotTables/pivotTable1");
    expect(report.documentElement.getAttribute("name")).toBe("DattumPivot");
    expect(report.documentElement.getAttribute("cacheId")).toBe("1");
    expect(
      part("workbook").querySelector("pivotCache")!.getAttribute("cacheId"),
    ).toBe("1");
    expect(report.querySelector("location")!.getAttribute("ref")).toBe("A1:D5");
    expect(report.querySelector("rowFields field")!.getAttribute("x")).toBe(
      "0",
    );
    expect(report.querySelector("colFields field")!.getAttribute("x")).toBe(
      "1",
    );
    const measure = report.querySelector("dataFields dataField")!;
    expect(measure.getAttribute("fld")).toBe("4");
    expect(measure.getAttribute("subtotal")).toBe("sum");
    const output = part("worksheets/sheet2");
    expect(
      [...output.querySelectorAll("row")].map((r) =>
        [...r.children].map((c) => c.textContent),
      ),
    ).toEqual([
      ["Sum - Amount", "Product"],
      ["Region", "Coffee", "Tea", "Total Result"],
      ["East", "6", "9", "15"],
      ["West", "12", "13.5", "25.5"],
      ["Total Result", "18", "22.5", "40.5"],
    ]);
    expect(book.sheets[1].rows).toBe(0);
  });
}

it("escapes XML in the table and pivot dictionaries without URL-encoding labels", () => {
  const model = salesTable(false, [
    ["North & South", 'Café <Tea> "B"', 2, 4.5],
    ["West", "Coffee", 1, 6],
  ]);
  const book = model.editor.getWorkbook();
  const files = unzipSync(
    encodeXlsx(book, "formatted", {
      source: "SalesData",
      sheetId: "summary",
      revision: book.revision,
      definition: model.getSnapshot().pivot.definition,
    }),
  );
  const table = strFromU8(files["xl/tables/table1.xml"]);
  const cache = strFromU8(files["xl/pivotCache/pivotCacheDefinition1.xml"]);
  expect.soft(table).toContain('name="Unit price"');
  expect.soft(table).toContain("SalesData[[#This Row],[Unit price]]");
  expect.soft(cache).toContain('v="North &amp; South"');
  expect.soft(cache).toContain('v="Café &lt;Tea&gt; &quot;B&quot;"');
});

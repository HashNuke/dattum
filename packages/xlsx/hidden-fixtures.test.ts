import { readFileSync } from "node:fs";
import { strFromU8, unzipSync } from "fflate";
import { expect, it } from "vitest";
import { decodeXlsx } from "./src/import.js";

function source(name: string) {
  const bytes = new Uint8Array(
    readFileSync(new URL("./fixtures/" + name + ".xlsx", import.meta.url)),
  );
  const parts = unzipSync(bytes);
  return {
    bytes,
    book: strFromU8(parts["xl/workbook.xml"]),
    rels: strFromU8(parts["xl/_rels/workbook.xml.rels"]),
    sheet: (index: number) =>
      strFromU8(parts["xl/worksheets/sheet" + index + ".xml"]),
  };
}

for (const dialect of ["strict", "transitional"]) {
  it.each(["hidden", "hidden-links"])(
    "pins %s in " +
      dialect +
      " with a hidden first sheet and an explicit fourth target",
    async (name) => {
      const { bytes, book, rels, sheet } = source(name + "-" + dialect);
      expect(book).toContain('<workbookView firstSheet="1" activeTab="3"/>');
      expect(book.match(/<sheet [^>]+>/g)).toEqual([
        '<sheet name="Rates" sheetId="61" r:id="tax" state="hidden"/>',
        '<sheet name="Orders" sheetId="7" r:id="source"/>',
        '<sheet name="Internal" sheetId="99" r:id="margin" state="veryHidden"/>',
        '<sheet name="Catalog" sheetId="13" r:id="active" state="visible"/>',
      ]);
      expect(rels.indexOf('Id="active"')).toBeLessThan(
        rels.indexOf('Id="source"'),
      );
      expect(sheet(4)).toContain('tabSelected="1"');
      const formulas = [1, 2, 3, 4].map((i) =>
        sheet(i)
          .match(/<f>([^<]+)<\/f><v>(\d+)<\/v>/)
          ?.slice(1),
      );
      expect(formulas).toEqual(
        name === "hidden-links"
          ? [
              ["Orders!B2*2", "10"],
              ["Internal!B2+B2", "12"],
              ["B2*2", "14"],
              ["Rates!C2+B2", "21"],
            ]
          : [6, 10, 14, 22].map((n) => ["B2*2", String(n)]),
      );
      // Hosts that have never opted in must not expose hidden tabs.
      await expect(decodeXlsx(bytes)).rejects.toMatchObject({
        code: "unsupported",
      });
    },
  );
}

it("keeps an independent Calc input with one ordinarily hidden worksheet", async () => {
  const { bytes, book } = source("hidden-calc");
  expect(book).toContain('activeTab="2"');
  expect(book.match(/<sheet [^>]+>/g)).toEqual([
    expect.stringMatching(/name="Rates".*state="hidden"/),
    expect.stringMatching(/name="Orders".*state="visible"/),
    expect.stringMatching(/name="Catalog".*state="visible"/),
  ]);
  await expect(decodeXlsx(bytes)).rejects.toMatchObject({
    code: "unsupported",
  });
});

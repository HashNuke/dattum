import { createHash } from "node:crypto";
import { expect, it } from "vitest";
import { strFromU8, unzipSync } from "fflate";
import { tableSample } from "./table-sample.js";
import { encodeXlsx } from "./src/export.js";
import { checkWriterDialect } from "./writer-contract.js";

it.each(["transitional", "strict"] as const)(
  "writes two owner-relative %s tables with matching product ranges",
  (dialect) => {
    const bytes = encodeXlsx(tableSample(), "formatted", undefined, dialect);
    checkWriterDialect(bytes, dialect);
    const parts = unzipSync(bytes);
    expect(Object.keys(parts)).toHaveLength(11);
    for (const [id, name, ref, fields] of [
      [1, "SalesData", "B4:D6", ["Units", "Unit price", "Amount"]],
      [2, "Inventory", "A1:B3", ["Item", "On  hand"]],
    ] as const) {
      const read = (key: string) => strFromU8(parts["xl/" + key]);
      const table = read("tables/table" + id + ".xml");
      const sheet = read("worksheets/sheet" + id + ".xml");
      expect(sheet).toContain(
        '<tableParts count="1"><tablePart r:id="table' +
          id +
          '"/></tableParts>',
      );
      const links = read("worksheets/_rels/sheet" + id + ".xml.rels");
      expect(links).toContain('Id="table' + id + '"');
      expect(links).toContain('Target="../tables/table' + id + '.xml"');
      expect(table).toContain(
        'id="' +
          id +
          '" name="' +
          name +
          '" displayName="' +
          name +
          '" ref="' +
          ref +
          '"',
      );
      expect(table).toContain('<autoFilter ref="' + ref + '"/>');
      expect(table).toContain('<tableColumns count="' + fields.length + '">');
      for (const [i, field] of fields.entries())
        expect(table).toContain(
          '<tableColumn id="' + (i + 1) + '" name="' + field + '"',
        );
      if (id === 1) {
        expect(table).toContain(
          "<calculatedColumnFormula>SalesData[[#This Row],[Units]]*SalesData[[#This Row],[Unit price]]</calculatedColumnFormula>",
        );
        expect(sheet).toContain('<c r="D5"><f>B5*C5</f></c>');
        expect(sheet).toContain('<c r="D6"><f>B6*C6</f></c>');
      } else expect(table).not.toContain("calculatedColumnFormula");
    }
    if (dialect === "transitional") {
      const digest = createHash("sha256");
      for (const [name, value] of Object.entries(parts).sort(([a], [b]) =>
        a < b ? -1 : 1,
      )) {
        digest.update(name + "\0" + value.length + "\0");
        digest.update(value);
      }
      expect(digest.digest("hex")).toBe(
        "59eac81cbe50e67cf69cbeed073d07e4286feacb8dcd9bc2f1e18daf4988428b",
      );
      expect(unzipSync(encodeXlsx(tableSample(), "formatted"))).toEqual(parts);
    }
  },
);

import { createHash } from "node:crypto";
import { readFileSync } from "node:fs";
import { strFromU8, unzipSync } from "fflate";
import { expect, it } from "vitest";
import { readStoredCell } from "@dattum/core";
import { decodeXlsx } from "./src/import.js";

const digests = {
  strict: "95b6f5dba4e270ba884fc154c57213f2fde308aba3a960724fb1a5984f8c2914",
  transitional:
    "5c2528159a1aa66569d2c76ee73a40a64905090b7848a1a5e942da0dcfd36800",
};
for (const [dialect, digest] of Object.entries(digests)) {
  const read = (name: string) =>
    new Uint8Array(
      readFileSync(
        new URL(
          "./fixtures/" + name + "-" + dialect + ".xlsx",
          import.meta.url,
        ),
      ),
    );
  it(
    "adds only Office metadata to the hand-authored " +
      dialect +
      " Orders control",
    async () => {
      const bytes = read("metadata"),
        plain = read("dialect");
      expect(createHash("sha256").update(bytes).digest("hex")).toBe(digest);
      const files = unzipSync(bytes);
      const original = unzipSync(plain);
      const worksheet = "xl/worksheets/sheet1.xml";
      expect(Object.keys(files)).toEqual(Object.keys(original));
      for (const key of Object.keys(files)) {
        if (![worksheet, "xl/workbook.xml", "xl/styles.xml"].includes(key))
          expect(files[key]).toEqual(original[key]);
      }
      const workbook = strFromU8(files["xl/workbook.xml"]);
      expect(workbook).toContain('Requires="x15"');
      expect(workbook).toContain('absPath url="file:///synthetic/orders/"');
      expect(workbook).toContain("revisionPtr");
      expect(workbook).toContain("calcFeatures");
      const styles = strFromU8(files["xl/styles.xml"]);
      expect(styles).toContain("defaultSlicerStyle");
      expect(styles).toContain("defaultTimelineStyle");
      const sheet = strFromU8(files[worksheet]);
      expect(sheet).toContain('<c r="B1"><v>5</v></c>');
      expect(sheet).toContain('<c r="C1"><f>B1*2</f><v>10</v></c>');
      expect(sheet.match(/:dyDescent=/g)).toHaveLength(3);
      const result = await decodeXlsx(bytes);
      expect(result.dialect).toEqual(dialect);
      expect(result.workbook).toEqual((await decodeXlsx(plain)).workbook);
      expect(
        readStoredCell(result.workbook.sheets[0], { row: 0, column: 0 }),
      ).toBe("Coffee");
      expect(result.compatibility?.parts).toMatchObject([
        {
          root: "workbook",
          ignoredAttributes: 1,
          ignoredElements: 1,
          noSelection: 1,
          extensions: 1,
        },
        { root: "styleSheet", ignoredAttributes: 1, extensions: 1 },
        { root: "worksheet", ignoredAttributes: 4 },
      ]);
      expect(JSON.stringify(result.compatibility)).not.toMatch(
        /synthetic|file:|orders|[A-F0-9]{8}-/i,
      );
    },
  );
}

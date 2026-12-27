import { readFileSync } from "node:fs";
import { expect, it } from "vitest";
import { strFromU8, strToU8, unzipSync } from "fflate";
import { openPackage } from "./src/opc.js";
import { pkgNS, relationships } from "./src/xml.js";

function fixture() {
  return new Map(
    Object.entries(
      unzipSync(
        new Uint8Array(
          readFileSync(
            new URL("./fixtures/dialect-strict.xlsx", import.meta.url),
          ),
        ),
      ),
    ),
  );
}
it("bounds individual identifiers and types before retaining them", () => {
  const items = fixture();
  const root = "_rels/.rels";
  const base = strFromU8(items.get(root)!);
  for (const [name, value] of [
    ["Id", "x".repeat(257)],
    ["Type", "urn:" + "x".repeat(2048)],
  ]) {
    items.set(
      root,
      strToU8(
        base.replace(new RegExp(name + '="[^"]+"'), name + '="' + value + '"'),
      ),
    );
    expect(() => openPackage(items)).toThrow(
      expect.objectContaining({ code: "limit" }),
    );
  }
});
it("budgets package metadata across owners independently from the relationship count", () => {
  const items = fixture();
  const link = (n: number) =>
    '<Relationship Id="rel' +
    n +
    '" Type="urn:' +
    "x".repeat(1900) +
    '" Target="/xl/styles.xml"/>';
  const xml = strToU8(
    '<Relationships xmlns="' +
      pkgNS +
      '">' +
      Array.from({ length: 3500 }, (_, i) => link(i)).join("") +
      "</Relationships>",
  );
  items.set("xl/_rels/styles.xml.rels", xml);
  expect(openPackage(items).links.get("xl/styles.xml")?.size).toBe(3500);
  items.set("xl/_rels/sharedStrings.xml.rels", xml);
  expect(() => openPackage(items)).toThrow(
    expect.objectContaining({ code: "limit" }),
  );
});
it("charges retained relationship metadata as the stream is read", () => {
  const items = fixture();
  const count: number[] = [];
  relationships(items, "xl/_rels/workbook.xml.rels", 3, (n) => count.push(n));
  expect(count.length).toBe(3);
  expect(count[0]).toBe(
    "first".length +
      "http://purl.oclc.org/ooxml/officeDocument/relationships/worksheet"
        .length +
      "worksheets/sheet1.xml".length,
  );
});
it("classifies duplicate part identities after IRI decoding as conflicts", () => {
  const items = fixture();
  items.set("xl/é.xml", new Uint8Array());
  items.set("XL/%C3%A9.xml", new Uint8Array());
  expect(() => openPackage(items)).toThrow(
    expect.objectContaining({ code: "conflict" }),
  );
});

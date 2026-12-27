import { readFileSync } from "node:fs";
import { strFromU8, strToU8 } from "fflate";
import { expect, it } from "vitest";
import { unpack } from "./src/archive.js";
import { decodeParts, decodeXlsx } from "./src/import.js";
import { preservationGraph } from "./src/preserve-package.js";
import { PreservationIssue } from "./src/preserve-xml.js";
import { strict } from "./src/vocabulary.js";
import { pkgNS, type Parts } from "./src/xml.js";

const input = (name = "dialect-strict") =>
  new Uint8Array(
    readFileSync(new URL("./fixtures/" + name + ".xlsx", import.meta.url)),
  );
const manifest = "[Content_Types].xml";
const rels = "xl/_rels/workbook.xml.rels";
const root = "_rels/.rels";
const sheet = "xl/worksheets/sheet1.xml";
const xml = '<Default Extension="xml" ContentType="application/xml"/>';
const extra = (kind: string, target: string) =>
  '<Relationship Id="extra" Type="' +
  strict.relNS +
  "/" +
  kind +
  '" Target="' +
  target +
  '"/>';
function patch(parts: Parts, path: string, before: string, after: string) {
  const value = strFromU8(parts.get(path)!);
  expect(value).toContain(before);
  parts.set(path, strToU8(value.replace(before, after)));
}
function add(parts: Parts, path: string, content: string) {
  const end = path === manifest ? "</Types>" : "</Relationships>";
  patch(parts, path, end, content + end);
}
const read = (parts: Parts) => preservationGraph(parts, decodeParts(parts));

for (const name of [
  "dialect-strict",
  "metadata-strict",
  "dialect-transitional",
  "metadata-transitional",
]) {
  it(
    "uses the same decoded graph and effective document in " + name,
    async () => {
      const bytes = input(name),
        parts = await unpack(bytes);
      const opened = decodeParts(parts);
      expect(opened.document).toEqual(await decodeXlsx(bytes));
      const graph = preservationGraph(parts, opened);
      expect(graph.book).toBe("xl/workbook.xml");
      expect(graph.sheets).toEqual([{ id: "first", path: sheet }]);
      expect(graph.styles).toBe("xl/styles.xml");
      expect(graph.strings).toBe("xl/sharedStrings.xml");
    },
  );
}

it("resolves the physical entry by owner and relationship, including a moved worksheet", async () => {
  const parts = await unpack(input());
  const path = "input/Málaga.xml";
  parts.set(path, parts.get(sheet)!);
  parts.delete(sheet);
  patch(parts, manifest, sheet, "input/M%C3%A1laga.xml");
  patch(parts, rels, "worksheets/sheet1.xml", "../input/Málaga.xml");
  add(parts, manifest, xml);
  expect(read(parts).sheets).toEqual([{ id: "first", path }]);
});

it.each<[string, (parts: Parts) => void]>([
  [
    "orphan",
    (parts) => {
      add(parts, manifest, xml);
      parts.set("other.xml", strToU8("<ignored/>"));
    },
  ],
  [
    "directory marker",
    (parts) => {
      parts.set("xl/", new Uint8Array());
    },
  ],
  [
    "unused active content default",
    (parts) =>
      add(
        parts,
        manifest,
        '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>',
      ),
  ],
  [
    "other default",
    (parts) =>
      add(parts, manifest, '<Default Extension="csv" ContentType="text/csv"/>'),
  ],
  [
    "external hyperlink",
    (parts) =>
      parts.set(
        "xl/worksheets/_rels/sheet1.xml.rels",
        strToU8(
          '<Relationships xmlns="' +
            pkgNS +
            '"><Relationship Id="two" Type="' +
            strict.relNS +
            '/hyperlink" Target="https://example.invalid" TargetMode="External"/></Relationships>',
        ),
      ),
  ],
  [
    "unreviewed owner",
    (parts) =>
      parts.set(
        "xl/worksheets/_rels/sheet1.xml.rels",
        strToU8('<Relationships xmlns="' + pkgNS + '"/>'),
      ),
  ],
  [
    "unknown root relationship",
    (parts) => add(parts, root, extra("other", "xl/styles.xml")),
  ],
  [
    "unlisted workbook relationship",
    (parts) => add(parts, rels, extra("calcChain", "styles.xml")),
  ],
  [
    "unused worksheet",
    (parts) => add(parts, rels, extra("worksheet", "worksheets/sheet1.xml")),
  ],
  [
    "skipped markup",
    (parts) =>
      patch(
        parts,
        rels,
        "<Relationships ",
        '<Relationships xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:u="urn:future" mc:Ignorable="u" u:extra="unsupported" ',
      ),
  ],
  [
    "signature",
    (parts) =>
      add(
        parts,
        root,
        '<Relationship Id="sig" Type="' +
          pkgNS +
          '/digital-signature/origin" Target="xl/styles.xml"/>',
      ),
  ],
])("rejects a readable package with %s", async (_, mutate) => {
  const parts = await unpack(input());
  mutate(parts);
  const opened = decodeParts(parts);
  expect(() => preservationGraph(parts, opened)).toThrow(PreservationIssue);
});

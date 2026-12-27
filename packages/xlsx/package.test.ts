import { readFileSync } from "node:fs";
import { expect, it } from "vitest";
import { strFromU8, strToU8, unzipSync } from "fflate";
import { openPackage } from "./src/opc.js";

const book = "xl/workbook.xml",
  wbRels = "xl/_rels/workbook.xml.rels",
  root = "_rels/.rels",
  types = "[Content_Types].xml";
const source = (profile = "strict") =>
  new Map(
    Object.entries(
      unzipSync(
        new Uint8Array(
          readFileSync(
            new URL("./fixtures/dialect-" + profile + ".xlsx", import.meta.url),
          ),
        ),
      ),
    ),
  );
function replace(
  parts: ReturnType<typeof source>,
  file: string,
  before: string | RegExp,
  after: string,
) {
  const xml = strFromU8(parts.get(file)!);
  const changed = xml.replace(before, after);
  expect(changed).not.toBe(xml);
  parts.set(file, strToU8(changed));
}
it.each(["strict", "transitional"])(
  "identifies %s from one root relationship and checks MIME",
  (dialect) => {
    const pkg = openPackage(source(dialect));
    expect(pkg.profile.dialect).toBe(dialect);
    expect(pkg.workbook).toMatchObject({
      path: book,
      owner: "",
      id: "book",
      contentType:
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
    });
    expect(pkg.links.get(book)?.get("first")).toMatchObject({
      owner: book,
      id: "first",
      path: "xl/worksheets/sheet1.xml",
    });
    expect(pkg.types.size).toBe(6);
  },
);
it("resolves relocated parts and selects overrides before defaults with case-insensitive extensions", () => {
  const items = source();
  function move(old: string, name: string) {
    items.set(name, items.get(old)!);
    items.delete(old);
  }
  move(book, "custom/dir/Book.dat");
  move(wbRels, "custom/dir/_rels/Book.dat.rels");
  move("xl/worksheets/sheet1.xml", "custom/Tasks%20Q1.Work");
  replace(items, root, book, "/CUSTOM/dir/book.dat");
  const rel = "custom/dir/_rels/Book.dat.rels";
  replace(items, rel, "worksheets/sheet1.xml", "../Tasks%20Q1.work");
  replace(items, rel, "styles.xml", "/xl/styles.xml");
  replace(items, rel, "sharedStrings.xml", "../../xl/sharedStrings.xml");
  replace(items, types, book, "custom/dir/book.dat");
  replace(
    items,
    types,
    'Override PartName="/xl/worksheets/sheet1.xml"',
    'Default Extension="WORK"',
  );
  replace(
    items,
    types,
    "</Types>",
    '<Default Extension="dat" ContentType="application/xml"/></Types>',
  );
  const pkg = openPackage(items);
  expect(pkg.workbook.path).toBe("custom/dir/Book.dat");
  expect(pkg.links.get(pkg.workbook.path)?.get("first")?.path).toBe(
    "custom/Tasks%20Q1.Work",
  );
});
it.each([
  [types, 'Extension="rels"', 'Extension="other"'],
  [types, "worksheet+xml", "styles+xml"],
  [types, "sheet.main+xml", "template.main+xml"],
  [types, "relationships+xml", "something+xml"],
  [
    types,
    "</Types>",
    '<Default Extension="rElS" ContentType="text/plain"/></Types>',
  ],
  [
    types,
    "</Types>",
    '<Override PartName="/XL/workbook.xml" ContentType="application/xml"/></Types>',
  ],
  [
    types,
    "</Types>",
    '<Override PartName="/XL/missing.xml" ContentType="application/xml"/></Types>',
  ],
  [types, "/xl/workbook.xml", "xl/workbook.xml"],
  [wbRels, "sharedStrings.xml", "missing.xml"],
  [wbRels, "styles.xml", "../../../xl/styles.xml"],
  [wbRels, 'Id="first"', 'Id="labels"'],
  [wbRels, 'Id="first"', 'Id=""'],
  [wbRels, 'Target="styles.xml"', 'TargetMode="" Target="styles.xml"'],
  [wbRels, 'Target="styles.xml"', 'TargetMode="External" Target="styles.xml"'],
  [
    root,
    'Type="http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument"',
    'Type="other"',
  ],
] as const)(
  "rejects unresolved or ambiguous part metadata in %s (%#)",
  (file, before, after) => {
    const parts = source();
    replace(parts, file, before, after);
    expect(() => openPackage(parts)).toThrow();
  },
);
it("detects two competing officeDocument roots or opposite relationships even in an unused part", () => {
  const other =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
  for (const [file, type] of [
    [root, "officeDocument"],
    [wbRels, "drawing"],
  ]) {
    const parts = source();
    replace(
      parts,
      file,
      "</Relationships>",
      '<Relationship Id="extra" Type="' +
        other +
        type +
        '" Target="/xl/workbook.xml"/></Relationships>',
    );
    expect(() => openPackage(parts)).toThrow(
      expect.objectContaining({ code: "conflict" }),
    );
  }
});
it.each([
  "application/vnd.ms-office.vbaProject",
  "application/vnd.ms-excel.macrosheet+xml",
  "application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml",
])("does not trust innocuous names for %s", (mime) => {
  const parts = source();
  parts.set("custom/data.bin", new Uint8Array());
  replace(
    parts,
    types,
    "</Types>",
    '<Default Extension="bin" ContentType="' + mime + '"/></Types>',
  );
  expect(() => openPackage(parts)).toThrow(
    expect.objectContaining({ code: "unsupported" }),
  );
});
it("does not bind an unreferenced styles part through its default file name", () => {
  const parts = source();
  replace(parts, wbRels, /<Relationship Id="formats".*?\/>/, "");
  expect(openPackage(parts).links.get(book)?.size).toBe(2);
});

it("bounds both package metadata streams during parsing", () => {
  const typesOnly = source();
  replace(
    typesOnly,
    types,
    "</Types>",
    Array.from(
      { length: 4097 },
      (_, i) =>
        '<Default Extension="x' + i + '" ContentType="application/xml"/>',
    ).join("") + "</Types>",
  );
  expect(() => openPackage(typesOnly)).toThrow(
    expect.objectContaining({ code: "limit" }),
  );
  const parts = source();
  replace(
    parts,
    wbRels,
    "</Relationships>",
    Array.from(
      { length: 65536 },
      (_, i) =>
        '<Relationship Id="link' +
        i +
        '" Type="urn:custom" Target="styles.xml"/>',
    ).join("") + "</Relationships>",
  );
  expect(() => openPackage(parts)).toThrow(
    expect.objectContaining({ code: "limit" }),
  );
}, 20000);
it.each([
  ["Id", "first", "bad id"],
  ["Id", "labels", "a:b"],
  ["Id", "formats", "000"],
  ["TargetMode", "Internal", "ExTeRnAL"],
])("rejects malformed %s value %s", (attr, from, to) => {
  const items = source();
  if (attr === "Id")
    replace(items, wbRels, 'Id="' + from + '"', 'Id="' + to + '"');
  else
    replace(items, wbRels, 'Id="first"', 'Id="first" TargetMode="' + to + '"');
  expect(() => openPackage(items)).toThrow();
});

it.each(["strict", "transitional"])(
  "refuses a relocated embedded package in %s even with arbitrary MIME",
  (profile) => {
    const parts = source(profile);
    parts.set("custom/data.bin", new Uint8Array());
    replace(
      parts,
      types,
      "</Types>",
      '<Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/></Types>',
    );
    replace(
      parts,
      wbRels,
      /Type="(.+)\/styles" Target="styles.xml"/,
      'Type="$1/package" Target="/custom/data.bin"',
    );
    expect(() => openPackage(parts)).toThrow(
      expect.objectContaining({ code: "unsupported" }),
    );
  },
);
it.each([
  [root, "Relationships", 'xml:base="/other/"'],
  [wbRels, "Relationship ", 'xml:base="/else/"'],
  [
    root,
    "Relationships",
    'xmlns:c="http://schemas.openxmlformats.org/markup-compatibility/2006" c:MustUnderstand="q"',
  ],
  [
    types,
    "Types",
    'xmlns:c="http://schemas.openxmlformats.org/markup-compatibility/2006" c:Ignorable="x"',
  ],
  [
    types,
    "Override ",
    'xmlns:c="http://schemas.openxmlformats.org/markup-compatibility/2006" c:ProcessContent="x:w"',
  ],
])(
  "refuses unsupported base or compatibility attributes on the %s %s element",
  (file, tag, attrs) => {
    const parts = source();
    replace(parts, file, "<" + tag, "<" + tag + " " + attrs + " ");
    expect(() => openPackage(parts)).toThrow();
  },
);
it("checks effective content type after resolving unused and overridden defaults", () => {
  const items = source();
  for (const ext of ["bin", "xml"])
    replace(
      items,
      types,
      "</Types>",
      '<Default Extension="' +
        ext +
        '" ContentType="application/vnd.ms-office.vbaProject"/></Types>',
    );
  expect(openPackage(items).links.size).toBe(2);
});
it.each(["??", "text/pl?ain", "text/plain;bad", "text/ plain", "text/*"])(
  "rejects malformed or unsupported default type %s",
  (mime) => {
    const parts = source();
    replace(
      parts,
      types,
      "</Types>",
      '<Default Extension="new" ContentType="' + mime + '"/></Types>',
    );
    expect(() => openPackage(parts)).toThrow();
  },
);

it("accepts a parameter on a non-OPC type", () => {
  const parts = source();
  replace(
    parts,
    types,
    "</Types>",
    '<Default Extension="new" ContentType="text/plain; charset=UTF-8"/></Types>',
  );
  expect(openPackage(parts).links.size).toBe(2);
});

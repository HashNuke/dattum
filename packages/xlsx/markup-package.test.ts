import { readFileSync } from "node:fs";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { expect, it } from "vitest";
import { decodeXlsx } from "./src/import.js";
import { makeInventory } from "./src/inventory.js";
import { readReport } from "./src/report.js";
import { pkgNS } from "./src/xml.js";
import { strict, transitional } from "./src/vocabulary.js";

const root = "_rels/.rels";
const manifest = "[Content_Types].xml";
const extra =
  'xmlns:m="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:q="urn:optional" xmlns:p="' +
  pkgNS +
  '" ';
function control(dialect = "strict") {
  const bytes = new Uint8Array(
    readFileSync(
      new URL("./fixtures/dialect-" + dialect + ".xlsx", import.meta.url),
    ),
  );
  const parts = unzipSync(bytes);
  function alter(part: string, from: string | RegExp, to: string) {
    const xml = strFromU8(parts[part]);
    const changed = xml.replace(from, to);
    expect(changed).not.toBe(xml);
    parts[part] = strToU8(changed);
  }
  return {
    bytes,
    alter,
    save: () => zipSync(parts, { mtime: new Date(2000, 0, 1) }),
  };
}

it.each(["strict", "transitional"])(
  "agrees with the %s flat graph across an OPC wrapper and dropped duplicate",
  async (dialect) => {
    const { bytes, alter, save } = control(dialect);
    alter(
      root,
      "<Relationships ",
      "<Relationships " +
        extra +
        'm:MustUnderstand="p" m:Ignorable="q" m:ProcessContent="q:wrap" q:attr="ignored" ',
    );
    alter(
      root,
      /<Relationship [^>]+\/>/,
      '<q:drop xml:base="/ignored/">$&</q:drop><q:wrap>$&</q:wrap>',
    );
    alter(
      "xl/_rels/workbook.xml.rels",
      "<Relationships ",
      "<Relationships " + extra + 'm:Ignorable="q" ',
    );
    alter(
      "xl/_rels/workbook.xml.rels",
      /<Relationship /g,
      '<Relationship q:hint="extra" ',
    );
    const changed = save();
    const flat = await decodeXlsx(bytes);
    const loaded = await decodeXlsx(changed);
    expect(loaded.observedParts).toEqual(flat.observedParts);
    expect(loaded.workbook).toEqual(flat.workbook);
    expect(loaded.blocked.join()).toMatch(/compatibility markup/i);
    const before = readReport(await makeInventory(bytes));
    const after = readReport(await makeInventory(changed));
    expect(after.status).toBe("indexed");
    expect(after.linkCount).toBe(before.linkCount);
    expect(after.connections("package", "outgoing")).toEqual(
      before.connections("package", "outgoing"),
    );
    const owner = before.parts.find((p) => p.role === "workbook")!.index;
    expect(after.connections(owner, "outgoing")).toEqual(
      before.connections(owner, "outgoing"),
    );
    expect(after.sourceSha256).not.toBe(before.sourceSha256);
  },
);

it.each([
  strict.sheetNS,
  strict.relNS,
  transitional.sheetNS,
  transitional.relNS,
  "urn:extra",
])("does not grant Relationship parts the %s vocabulary", async (uri) => {
  const { alter, save } = control();
  alter(
    root,
    "<Relationships ",
    "<Relationships " + extra + 'xmlns:n="' + uri + '" m:MustUnderstand="n" ',
  );
  await expect(decodeXlsx(save())).rejects.toMatchObject({
    code: "unsupported",
  });
});

it.each([
  [
    root,
    "<Relationships ",
    "<Relationships " + extra + 'm:Ignorable="q" xml:base="elsewhere" ',
  ],
  [
    root,
    "<Relationship ",
    "<Relationship " + extra + 'm:MustUnderstand="p" xml:base="elsewhere" ',
  ],
  [root, "</Relationships>", "<extLst/></Relationships>"],
  [manifest, "<Types ", "<Types " + extra + 'm:Ignorable="q" '],
  [manifest, "<Override ", "<Override " + extra + 'm:MustUnderstand="" '],
  [
    manifest,
    "</Types>",
    "<m:AlternateContent " +
      extra +
      '><m:Choice Requires="p"/></m:AlternateContent></Types>',
  ],
])(
  "does not allow xml:base or unauthorized extension points in %s (%#)",
  async (part, from, to) => {
    const { alter, save } = control();
    alter(part, from, to);
    const bytes = save();
    await expect(decodeXlsx(bytes)).rejects.toMatchObject({
      code: "unsupported",
    });
    expect(readReport(await makeInventory(bytes))).toMatchObject({
      status: "partial",
      issue: { code: "unsupported" },
    });
  },
);

it.each(["before", "after", "inside"])(
  "rejects promoted text %s a package link even across a tag boundary",
  async (where) => {
    for (const text of [
      "value",
      "<![CDATA[value]]>",
      "&#xA0;",
      " \t\r\n",
      "<q:drop>value</q:drop>",
    ]) {
      const { alter, save } = control();
      alter(
        root,
        "<Relationships ",
        "<Relationships " +
          extra +
          'm:Ignorable="q" m:ProcessContent="q:keep" ',
      );
      const promoted = "<q:keep>" + text + "</q:keep>";
      alter(
        root,
        /(<Relationship [^>]+)\/>/,
        where === "before"
          ? promoted + "$&"
          : where === "after"
            ? "$&" + promoted
            : "$1>" + promoted + "</Relationship>",
      );
      const input = save();
      if (text.startsWith(" ") || text.startsWith("<q:drop>")) {
        expect((await decodeXlsx(input)).dialect).toBe("strict");
        expect((await makeInventory(input)).status).toBe("indexed");
      } else {
        await expect(decodeXlsx(input)).rejects.toMatchObject({
          code: "corrupt",
        });
        expect(await makeInventory(input)).toMatchObject({
          status: "partial",
          issue: { code: "corrupt" },
        });
      }
    }
  },
);
it("refuses character data in the element-only media types stream", async () => {
  const { alter, save } = control();
  alter(manifest, "<Override ", "unexpected<Override ");
  await expect(decodeXlsx(save())).rejects.toMatchObject({ code: "corrupt" });
});

it("consumes only the selected relationship in both inventory and workbook loading", async () => {
  const { alter, save, bytes } = control();
  alter(
    root,
    /<Relationship [^>]+\/>/,
    "<m:AlternateContent " +
      extra +
      'xmlns:s="' +
      strict.sheetNS +
      '"><m:Choice Requires="s"><Relationship Id="book" Target="absent.xml" Type="urn:future"/></m:Choice><m:Choice Requires="p">$&</m:Choice><m:Fallback>$&</m:Fallback></m:AlternateContent>',
  );
  const input = save();
  const flat = await decodeXlsx(bytes);
  const loaded = await decodeXlsx(input);
  expect(loaded.observedParts).toEqual(flat.observedParts);
  expect(loaded.workbook).toEqual(flat.workbook);
  expect(loaded.blocked.join()).toMatch(/compatibility markup/i);
  const before = readReport(await makeInventory(bytes));
  const after = readReport(await makeInventory(input));
  expect(after.status).toBe("indexed");
  expect(after.connections("package", "outgoing")).toEqual(
    before.connections("package", "outgoing"),
  );
});

import { readFileSync } from "node:fs";
import { expect, it, vi } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { salesTable } from "../../apps/playground/src/sales-table.js";
import { encodeXlsx } from "./src/export.js";
import { decodeXlsx } from "./src/import.js";
import { makeInventory } from "./src/inventory.js";
import { pkgNS, scan, type Parts } from "./src/xml.js";
import { strict, transitional } from "./src/vocabulary.js";

const mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const binds = 'xmlns:m="' + mc + '" xmlns:x="urn:future"';
const manifest = "[Content_Types].xml";
const path = "xl/worksheets/sheet1.xml";
const control = (name = "dialect-strict") =>
  new Uint8Array(
    readFileSync(new URL("./fixtures/" + name + ".xlsx", import.meta.url)),
  );
const plain = {
  ignoredElements: 0,
  ignoredAttributes: 0,
  promoted: 0,
  extensions: 0,
  choices: 0,
  fallbacks: 0,
  skippedBranches: 0,
  noSelection: 0,
};

it("omits a compatibility report for untouched input and unused declarations", async () => {
  const files = unzipSync(control());
  files[path] = strToU8(
    strFromU8(files[path]).replace(
      "<worksheet ",
      "<worksheet " + binds + ' m:Ignorable="x" ',
    ),
  );
  expect(
    "compatibility" in
      (await decodeXlsx(zipSync(files, { mtime: new Date(2000, 0, 1) }))),
  ).toBe(false);
});

it("identifies consumed parts using inspector indexes, with bounded categories and no payloads", async () => {
  const files = unzipSync(control());
  files[path] = strToU8(
    strFromU8(files[path])
      .replace(
        "<worksheet ",
        "<worksheet " +
          binds +
          ' m:Ignorable="x" m:ProcessContent="x:keep" x:extra="private" ',
      )
      .replace("<sheetData>", "<x:skip><x:nested/></x:skip><x:keep><sheetData>")
      .replace(
        "</sheetData>",
        '</sheetData></x:keep><m:AlternateContent><m:Choice Requires="x"/></m:AlternateContent><extLst><ext uri="private"/></extLst>',
      ),
  );
  const input = zipSync(files, { mtime: new Date(2000, 0, 1) });
  const report = (await decodeXlsx(input)).compatibility;
  const graph = await makeInventory(input);
  const index = graph.parts.findIndex((p) => p.name === path);
  expect(index).toBeGreaterThan(-1);
  expect(report).toEqual({
    partCount: 1,
    truncated: false,
    parts: [
      {
        ...plain,
        index,
        root: "worksheet",
        ignoredElements: 1,
        ignoredAttributes: 1,
        promoted: 1,
        extensions: 1,
        noSelection: 1,
        skippedBranches: 1,
        blocksCopy: true,
      },
    ],
  });
  expect(JSON.stringify(report)).not.toMatch(
    /urn:future|private|x:skip|sheet1/,
  );
});

it("distinguishes confirmed workbook metadata omission from a blocked edited copy", async () => {
  const result = await decodeXlsx(control("typed-calc"));
  expect(result.compatibility?.parts).toEqual([
    {
      ...plain,
      root: "workbook",
      index: expect.any(Number),
      extensions: 1,
      blocksCopy: false,
    },
  ]);
  expect(result.blocked).toEqual([]);
  expect(result.warnings.join()).toMatch(/workbook extensions/i);
});

it("keeps a signature restriction independent of an otherwise permitted extension omission", async () => {
  const files = unzipSync(control("typed-calc"));
  files["_xmlsignatures/sig1.xml"] = strToU8("<marker/>");
  const input = zipSync(files, { mtime: new Date(2000, 0, 1) });
  const loaded = await decodeXlsx(input);
  expect(loaded.compatibility?.parts).toMatchObject([
    { root: "workbook", extensions: 1, blocksCopy: false },
  ]);
  expect(loaded.warnings.join()).toMatch(/workbook extensions/i);
  expect(loaded.blocked.join()).toMatch(/signature.*original/i);
});

it("never charges failed or repeated scans, including a rescan which fails", () => {
  const xml = '<worksheet xmlns="' + strict.sheetNS + '"><extLst/></worksheet>';
  const items: Parts = new Map([[path, strToU8(xml)]]);
  items.compatibility = new Map();
  const read = () => scan(items, path, strict.sheetNS, "worksheet", () => {});
  items.set(path, strToU8(xml.slice(0, -1)));
  expect(read).toThrow();
  expect(items.compatibility.size).toBe(0);
  items.set(path, strToU8(xml));
  read();
  read();
  expect(items.compatibility.get(path)?.extensions).toBe(1);
  items.set(path, strToU8(xml + "extra"));
  expect(read).toThrow();
  expect(items.compatibility.get(path)?.extensions).toBe(1);
});

it("caps disclosed parts without weakening the export decision", async () => {
  const files = unzipSync(control());
  files[manifest] = strToU8(
    strFromU8(files[manifest]).replace(
      "<Override ",
      '<Default Extension="bin" ContentType="application/octet-stream"/><Override ',
    ),
  );
  for (let i = 0; i < 131; i++) {
    files["extra/" + i + ".bin"] = strToU8("data");
    files["extra/_rels/" + i + ".bin.rels"] = strToU8(
      '<Relationships xmlns="' +
        pkgNS +
        '" ' +
        binds +
        ' m:Ignorable="x" x:flag="private"/>',
    );
  }
  // Cross a DOS timestamp boundary for every header in the large control.
  let now = Date.UTC(2026, 0, 1);
  const clock = vi.spyOn(Date, "now").mockImplementation(() => (now += 2000));
  let bytes: Uint8Array<ArrayBuffer>;
  try {
    bytes = zipSync(files, { mtime: new Date(2000, 0, 1) });
  } finally {
    clock.mockRestore();
  }
  const { compatibility, blocked } = await decodeXlsx(bytes);
  expect(compatibility).toMatchObject({ partCount: 131, truncated: true });
  expect(compatibility!.parts).toHaveLength(128);
  expect(new Set(compatibility!.parts.map((part) => part.index)).size).toBe(
    128,
  );
  expect(JSON.stringify(compatibility).length).toBeLessThan(32768);
  expect(blocked.join()).toMatch(/compatibility markup/i);
});

for (const { sheetNS: ns, dialect } of [strict, transitional]) {
  it(
    "projects all consumed " +
      dialect +
      " workbook, style, table and pivot parts exactly once",
    async () => {
      const source = salesTable();
      const book = source.editor.getWorkbook();
      const pivot = encodeXlsx(
        book,
        "formatted",
        {
          source: "SalesData",
          sheetId: "summary",
          revision: book.revision,
          definition: source.getSnapshot().pivot.definition,
        },
        dialect,
      );
      source.dispose();
      const roots = new Set<string>();
      for (const input of [control("dialect-" + dialect), pivot]) {
        const flat = await decodeXlsx(input);
        const files = unzipSync(input);
        const paths = [...new Set(flat.observedParts.map((p) => p.path))];
        // The unselected path deliberately has the wrong root for every part.
        for (const [i, name] of paths.entries()) {
          const body = strFromU8(files[name]).replace(/^<\?xml[^?]*\?>/, "");
          const branches =
            i % 2
              ? '<m:Choice Requires="x"><x:other/></m:Choice><m:Fallback>' +
                body +
                "</m:Fallback>"
              : '<m:Choice Requires="s">' +
                body +
                "</m:Choice><m:Fallback><x:other/></m:Fallback>";
          files[name] = strToU8(
            "<m:AlternateContent " +
              binds +
              ' xmlns:s="' +
              ns +
              '">' +
              branches +
              "</m:AlternateContent>",
          );
        }
        const updated = await decodeXlsx(
          zipSync(files, { mtime: new Date(2000, 0, 1) }),
        );
        expect(updated.workbook).toEqual(flat.workbook);
        expect(updated.pivot).toEqual(flat.pivot);
        expect(updated.observedParts).toEqual(flat.observedParts);
        expect(updated.compatibility?.partCount).toBe(paths.length);
        expect(updated.blocked.join()).toMatch(/compatibility markup/i);
        const indexes = Object.keys(files);
        for (const part of updated.compatibility!.parts) {
          const position = paths.indexOf(indexes[part.index]);
          expect(position).toBeGreaterThanOrEqual(0);
          expect(part).toMatchObject({
            ...plain,
            choices: 1 - (position % 2),
            fallbacks: position % 2,
            skippedBranches: 1,
            blocksCopy: true,
          });
          roots.add(part.root);
        }
      }
      expect([...roots].sort()).toEqual([
        "pivotCacheDefinition",
        "pivotCacheRecords",
        "pivotTableDefinition",
        "sst",
        "styleSheet",
        "table",
        "workbook",
        "worksheet",
      ]);
    },
  );
}

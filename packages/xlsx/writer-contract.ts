import { SaxesParser } from "saxes";
import { unzipSync, strFromU8 } from "fflate";
import assert from "node:assert/strict";
import { posix } from "node:path";

// Expected declarations are independent of the runtime reader and writer.
// Package XSDs accept arbitrary relationship type URIs. Check those by hand.
const packageNS = "http://schemas.openxmlformats.org/package/2006/";
const sheets = {
  strict: "http://purl.oclc.org/ooxml/spreadsheetml/main",
  transitional: "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
};
const rels = {
  strict: "http://purl.oclc.org/ooxml/officeDocument/relationships/",
  transitional:
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/",
};
const targets: Record<string, string> = {
  officeDocument: "workbook",
  worksheet: "worksheet",
  sharedStrings: "sst",
  styles: "styleSheet",
  table: "table",
  pivotTable: "pivotTableDefinition",
  pivotCacheRecords: "pivotCacheRecords",
  pivotCacheDefinition: "pivotCacheDefinition",
};

/** Cross-check the ordinary writer output against its intended dialect,
 * independently of import success. This is intentionally a closed set of
 * writer parts, not a validator for arbitrary user documents. */
export function checkWriterDialect(
  bytes: Uint8Array,
  profile: keyof typeof sheets,
) {
  const files = unzipSync(bytes);
  const defaults = new Map<string, string>();
  const declarations = new Map<string, string>();
  const roots = new Map<string, string>();
  const refs: { name: string; id: string; type: string }[] = [];
  const links = new Map<string, { name: string; type: string }>();
  const prefix = rels[profile];
  let office = 0;
  for (const [name, part] of Object.entries(files)) {
    const manifest = name === "[Content_Types].xml";
    const stream = name.endsWith(".rels");
    const owner =
      name === "_rels/.rels"
        ? ""
        : name.replace(/(^|\/)_rels\/([^/]+)\.rels$/, "$1$2");
    const ns = manifest
      ? packageNS + "content-types"
      : stream
        ? packageNS + "relationships"
        : sheets[profile];
    if (stream && owner) assert(owner !== name && files[owner], name);
    const parser = new SaxesParser({ xmlns: true });
    parser.on("opentag", (tag) => {
      assert.equal(tag.uri, ns, name + " " + tag.local);
      if (!roots.has(name)) roots.set(name, tag.local);
      const get = (key: string) => tag.attributes[key]?.value;
      if (manifest && tag.local === "Default") {
        const extension = get("Extension").toLowerCase();
        assert(extension && !defaults.has(extension), extension);
        defaults.set(extension, get("ContentType"));
      }
      if (manifest && tag.local === "Override") {
        const path = get("PartName");
        const part = path.slice(1);
        assert(
          path.startsWith("/") &&
            Object.hasOwn(files, part) &&
            !declarations.has(part),
          path,
        );
        declarations.set(part, get("ContentType"));
      }
      if (stream && tag.local === "Relationship") {
        const type = get("Type");
        assert(type.startsWith(prefix), type);
        const kind = type.slice(prefix.length);
        assert(Object.hasOwn(targets, kind), type);
        const rel = get("Target");
        assert.equal(get("TargetMode") ?? "Internal", "Internal");
        assert(rel && !rel.includes(":") && !rel.includes("//"));
        // Keep paths relative so normalization cannot silently drop excess "..".
        const target = rel.startsWith("/")
          ? posix.normalize(rel.slice(1))
          : posix.join(posix.dirname(owner), rel);
        assert(
          !target.startsWith("../") && Object.hasOwn(files, target),
          target,
        );
        assert(get("Id")?.trim());
        const key = owner + "#" + get("Id");
        assert(!links.has(key), key);
        links.set(key, { name: target, type: kind });
        if (kind === "officeDocument") {
          assert.equal(owner, "");
          office++;
        }
      }
      if (tag.local === "workbook")
        assert.equal(get("conformance") ?? "transitional", profile);
      const expected = (
        {
          sheet: "worksheet",
          tablePart: "table",
          pivotCache: "pivotCacheDefinition",
          pivotCacheDefinition: "pivotCacheRecords",
        } as Record<string, string>
      )[tag.local];
      if (expected) {
        const ref = Object.values(tag.attributes).find(
          (a) => a.local === "id" && a.uri === prefix.slice(0, -1),
        );
        assert(ref, name + " reference");
        refs.push({ name, id: ref.value, type: expected });
      }
      for (const a of Object.values(tag.attributes)) {
        if (
          a.uri === "http://www.w3.org/2000/xmlns/" ||
          a.uri === "http://www.w3.org/XML/1998/namespace" ||
          !a.uri
        )
          continue;
        assert.equal(a.uri, prefix.slice(0, -1), name);
      }
    });
    parser.write(strFromU8(part)).close();
  }
  assert.equal(office, 1);
  assert.equal(roots.get("[Content_Types].xml"), "Types");
  const reached = new Set<string>();
  for (const link of links.values()) {
    assert.equal(roots.get(link.name), targets[link.type], link.name);
    const mime = link.type === "officeDocument" ? "sheet.main" : link.type;
    assert.equal(
      declarations.get(link.name),
      "application/vnd.openxmlformats-officedocument.spreadsheetml." +
        mime +
        "+xml",
    );
    reached.add(link.name);
  }
  for (const ref of refs)
    assert.equal(links.get(ref.name + "#" + ref.id)?.type, ref.type);
  for (const [name, root] of roots) {
    if (name.endsWith(".rels")) {
      assert.equal(root, "Relationships");
      assert.equal(
        declarations.has(name) ? declarations.get(name) : defaults.get("rels"),
        "application/vnd.openxmlformats-package.relationships+xml",
        name,
      );
    } else if (name !== "[Content_Types].xml") assert(reached.has(name), name);
  }
}

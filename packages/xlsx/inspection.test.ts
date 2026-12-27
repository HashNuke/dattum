import { readFileSync } from "node:fs";
import { createHash } from "node:crypto";
import { it, expect } from "vitest";
import { unzipSync, zipSync, strToU8, strFromU8 } from "fflate";
import { makeInventory } from "./src/inventory.js";
import { readReport } from "./src/report.js";

const source = (name = "dialect-strict") =>
  new Uint8Array(
    readFileSync(new URL("./fixtures/" + name + ".xlsx", import.meta.url)),
  );
const digest = (bytes: Uint8Array) =>
  createHash("sha256").update(bytes).digest("hex");
const testHost = "probe.vendor.invalid";
const root = "_rels/.rels";
const manifest = "[Content_Types].xml";
const file = "xl/workbook.xml";
function graph() {
  const items = unzipSync(source());
  function append(name: string, tags: string) {
    items[name] = strToU8(
      strFromU8(items[name]).replace(/<\/\w+>\s*$/, (s) => tags + s),
    );
  }
  function link(id: string, path: string) {
    return (
      '<Relationship Id="' +
      id +
      '" Type="https://' +
      testHost +
      '/kind" Target="' +
      path +
      '"/>'
    );
  }
  function children(name: string, links: string) {
    items["extras/_rels/" + name + ".bin.rels"] = strToU8(
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        links +
        "</Relationships>",
    );
  }
  append(
    manifest,
    '<Default Extension="bin" ContentType="application/octet-stream;from=' +
      testHost +
      '"/>',
  );
  append(root, link("start", "extras/a.bin") + link("shared", "extras/c.bin"));
  for (const name of ["a", "b", "c", "orphan", "child"])
    items["extras/" + name + ".bin"] = strToU8(name === "c" ? "" : name);
  items["extras/dir/"] = new Uint8Array();
  children("a", link("same", "b.bin") + link("self", "a.bin"));
  children("b", link("same", "a.bin") + link("shared", "c.bin"));
  children("orphan", link("same", "child.bin"));
  return items;
}
async function inspect(items: ReturnType<typeof graph>) {
  const data = await makeInventory(zipSync(items));
  expect(JSON.stringify(data)).not.toContain(testHost);
  return readReport(structuredClone(data));
}
it("hashes each uncompressed part including the manifest using its original bytes", async () => {
  const input = source();
  const parts = unzipSync(input);
  const report = readReport(await makeInventory(input));
  expect(report).toMatchObject({
    status: "indexed",
    dialect: "strict",
    sourceSha256: digest(input),
    linkCount: 4,
    hasSignature: false,
  });
  expect(report.parts.length).toBe(7);
  for (const [i, p] of report.parts.entries()) {
    expect(p.index).toBe(i);
    expect(p.reachable).toBe(true);
    expect(p.sha256).toBe(digest(parts[p.name]));
    expect(p.bytes).toBe(parts[p.name].length);
    expect(p.compressedBytes).toBeGreaterThan(0);
    expect(Object.isFrozen(p)).toBe(true);
  }
  const book = report.parts.find((p) => p.name === file)!;
  expect(report.parts.find((p) => p.name === manifest)).toMatchObject({
    role: "manifest",
    mediaType: null,
    owner: null,
  });
  expect(report.parts.find((p) => p.name === root)).toMatchObject({
    role: "relationships",
    owner: "package",
  });
  expect(
    report.parts.find((p) => p.name === "xl/_rels/workbook.xml.rels"),
  ).toMatchObject({ role: "relationships", owner: book.index });
  expect(book.role).toBe("workbook");
  expect(report.connections("package", "outgoing")).toEqual([
    {
      id: "book",
      kind: "officeDocument",
      owner: "package",
      target: book.index,
    },
  ]);
  expect(report.connections(book.index, "incoming")[0].id).toBe("book");
  expect(report.connections(book.index, "outgoing", 1, 1)[0].id).toBe("labels");
  expect(report.connectionCount(book.index, "outgoing")).toBe(3);
  expect(() => report.connections(-1, "outgoing")).toThrow(RangeError);
  expect(() => report.connections(book.index, "outgoing", 0, 41)).toThrow(
    RangeError,
  );
  expect(() => report.connections(book.index, "outgoing", NaN)).toThrow(
    RangeError,
  );
  expect(Object.isFrozen(report.parts)).toBe(true);
  expect(Object.isFrozen(report)).toBe(true);
});
it("distinguishes reachability, empty records, shared targets and cycles without recursion", async () => {
  const report = await inspect(graph());
  expect(report.status).toBe("indexed");
  const get = (name: string) =>
    report.parts.find((p) => p.name === "extras/" + name)!;
  const a = get("a.bin"),
    b = get("b.bin"),
    c = get("c.bin");
  expect(report.parts.length).toBe(16);
  expect(c).toMatchObject({
    reachable: true,
    role: "opaque",
    bytes: 0,
    sha256: digest(new Uint8Array()),
    mediaType: "application/octet-stream",
  });
  expect(report.connections(a.index, "incoming")).toHaveLength(3);
  expect(report.connections(c.index, "incoming").map((e) => e.id)).toEqual([
    "shared",
    "shared",
  ]);
  for (const [owner, target] of [
    [a, b],
    [b, a],
  ])
    expect(report.connections(owner.index, "outgoing")[0]).toEqual({
      id: "same",
      owner: owner.index,
      target: target.index,
      kind: "other",
    });
  expect(get("orphan.bin").reachable).toBe(false);
  expect(get("_rels/orphan.bin.rels").reachable).toBe(false);
  expect(get("child.bin").reachable).toBe(false);
  expect(get("dir/")).toMatchObject({ role: "directory", reachable: null });
});
it.each([
  "extras/missing.bin",
  "extras/dir/",
  "[Content_Types].xml",
  "_rels/.rels",
])(
  "reports a partial directory and no provisional graph for an invalid target %s",
  async (bad) => {
    const parts = graph();
    parts[root] = strToU8(strFromU8(parts[root]).replace("extras/a.bin", bad));
    const report = await inspect(parts);
    expect(report).toMatchObject({
      status: "partial",
      dialect: null,
      hasSignature: null,
      linkCount: 0,
      issue: { code: "corrupt" },
    });
    expect(report.parts.every((p) => p.reachable === null)).toBe(true);
    expect(report.parts.length).toBe(16);
  },
);
it("reports an orphan relationship stream without inventing an owner", async () => {
  const parts = graph();
  delete parts["extras/orphan.bin"];
  expect((await inspect(parts)).issue?.code).toBe("corrupt");
});
it("does not copy any external destination to the report", async () => {
  const wire = await makeInventory(source("calc-catalog"));
  expect(JSON.stringify(wire)).not.toContain("example.invalid");
  const report = readReport(wire);
  const sheet = report.parts.find((p) => p.role === "worksheet")!;
  expect(report.connections(sheet.index, "outgoing")).toEqual([
    { id: "rId1", kind: "hyperlink", owner: sheet.index, target: "external" },
  ]);
  expect(report.dialect).toBe("transitional");
});
it("reserves originals when a signature marker is present and preserves all entry bytes", async () => {
  const parts = graph();
  parts["_xmlsignatures/origin.bin"] = strToU8("sample");
  const report = await inspect(parts);
  expect(report.hasSignature).toBe(true);
  expect(
    report.parts.find((p) => p.name === "_xmlsignatures/origin.bin"),
  ).toMatchObject({ role: "signature", reachable: false });
});
it("rejects an invalid container outright", async () => {
  await expect(makeInventory(strToU8("invalid"))).rejects.toMatchObject({
    code: "corrupt",
  });
});

it("classifies only known relationship URIs as signature or metadata", async () => {
  const parts = graph();
  const ns = "http://purl.oclc.org/ooxml/officeDocument/relationships/";
  const pkg = "http://schemas.openxmlformats.org/package/2006/relationships/";
  parts[root] = strToU8(
    strFromU8(parts[root]).replace(
      "</Relationships>",
      [ns + "signature", pkg + "digital-signature/custom", ns + "metadata"]
        .map(
          (type, i) =>
            '<Relationship Id="marker' +
            i +
            '" Type="' +
            type +
            '" Target="xl/styles.xml"/>',
        )
        .join("") + "</Relationships>",
    ),
  );
  const report = await inspect(parts);
  expect(report.hasSignature).toBe(false);
  expect(
    report
      .connections("package", "outgoing")
      .slice(-3)
      .map((e) => e.kind),
  ).toEqual(["other", "other", "other"]);
});
it("bounds inherited media type labels before they can be repeated across the graph", async () => {
  const parts = graph();
  parts[manifest] = strToU8(
    strFromU8(parts[manifest]).replace(
      "application/octet-stream",
      "application/x-sample-" + "x".repeat(8192),
    ),
  );
  for (let i = 0; i < 1050; i++)
    parts["extras/item" + i + ".bin"] = new Uint8Array();
  const report = await inspect(parts);
  expect(report).toMatchObject({ status: "partial", issue: { code: "limit" } });
  expect(report.parts.every((p) => p.mediaType === null)).toBe(true);
});

it.each([
  ["python-seek", "strict", false, 1],
  ["python-stream", "strict", false, 1],
  ["AsNeeded-seek", "transitional", false, 0],
  ["AsNeeded-stream", "transitional", false, 0],
  ["Always-seek", "transitional", true, 7],
  ["Always-stream", "transitional", true, 7],
  ["AlwaysWithCompatibility-seek", "transitional", true, 7],
  ["AlwaysWithCompatibility-stream", "transitional", true, 7],
] as const)(
  "reports the storage used for %s independently of worksheet dialect",
  async (name, dialect, directory, entries) => {
    const original = source("dialect-" + dialect);
    const sample = source("zip64/" + name);
    const report = readReport(await makeInventory(sample));
    const ordinary = readReport(await makeInventory(original));
    expect(report.zip64).toEqual({ directory, entries });
    expect(Object.isFrozen(report.zip64)).toBe(true);
    expect(ordinary.zip64).toEqual({ directory: false, entries: 0 });
    expect(report.sourceSha256).not.toEqual(ordinary.sourceSha256);
    expect(report.dialect).toBe(dialect);
    expect(report.status).toBe("indexed");
    // The archive sizes may differ. Every expanded item, hash, and role agrees.
    const omitCompressed = (p: { compressedBytes: number }) => ({
      ...p,
      compressedBytes: undefined,
    });
    expect(report.parts.map(omitCompressed)).toEqual(
      ordinary.parts.map(omitCompressed),
    );
    const sheet = report.parts.find((p) => p.role === "worksheet")!;
    expect(sheet.compressedBytes).toBe(dialect === "strict" ? 227 : 233);
  },
);
it("distinguishes an older report with no ZIP observations", async () => {
  const { zip64, ...old } = await makeInventory(source());
  expect(zip64).toBeDefined();
  expect(readReport(old).zip64).toBeUndefined();
  expect("zip64" in readReport(old)).toBe(false);
});

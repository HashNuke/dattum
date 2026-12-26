import { expect, it } from "vitest";
import { strToU8, zipSync } from "fflate";
import { readSchema, linkSchemas } from "./schema.js";
import { fingerprint, inspectArchive, countDigest } from "./archive.js";

const source = { part: 1, sha256: "a".repeat(64), file: "demo.xsd" };
const fixture = `<s:schema xmlns:s="http://www.w3.org/2001/XMLSchema"
 xmlns="urn:demo" xmlns:m="urn:other" targetNamespace="urn:demo" elementFormDefault="qualified">
 <s:element name="root" type="Record"/>
 <s:complexType name="Record">
   <s:choice maxOccurs="unbounded">
     <s:element name="id" type="s:int" minOccurs="0"/>
     <s:element name="nested"><s:complexType>
       <s:attribute name="id" type="m:ID" use="required"/>
       <s:attribute name="mode" fixed="auto"/>
     </s:complexType></s:element>
     <s:element ref="root"/>
   </s:choice>
   <s:attribute name="id" type="s:int" default="0"/>
   <s:attribute xmlns:m="urn:local" ref="m:override"/>
 </s:complexType>
 <s:simpleType name="Flag"><s:union memberTypes="s:boolean m:Flag"/></s:simpleType>
 <s:simpleType name="Category"><s:restriction base="s:string">
   <s:enumeration value="a"/><s:enumeration value="b"/>
 </s:restriction></s:simpleType>
</s:schema>`;
const schema = (xml = fixture) => readSchema(source, xml);

it("distinguishes anonymous, nested and local declarations and source editions", () => {
  const a = schema(),
    b = readSchema({ ...source, sha256: "b".repeat(64) }, fixture);
  expect(a).toEqual(schema());
  expect(a.namespace).toBe("urn:demo");
  expect(new Set(a.nodes.map((n) => n.id)).size).toBe(a.nodes.length);
  expect(a.nodes[0].id).not.toBe(b.nodes[0].id);
  const ids = a.nodes.filter((n) => n.attributes.name === "id");
  expect(ids.map((n) => n.name)).toEqual(["{urn:demo}id", "{}id", "{}id"]);
  expect(ids.map((n) => n.attributes.default)).toEqual([
    undefined,
    undefined,
    "0",
  ]);
  expect(ids[0].attributes.minOccurs).toBe("0");
  expect(ids[1].attributes.use).toBe("required");
  expect(ids[2].path).not.toBe(ids[1].path);
  const owner = a.nodes.find((n) => n.id === ids[1].parent)!;
  expect(owner.kind).toBe("complexType");
  expect(owner.name).toBeUndefined();
  expect(a.nodes.find((n) => n.kind === "choice")?.attributes.maxOccurs).toBe(
    "unbounded",
  );
  expect(a.nodes.find((n) => n.attributes.fixed)?.attributes.fixed).toBe(
    "auto",
  );
  expect(
    a.nodes
      .filter((n) => n.kind === "enumeration")
      .map((n) => n.attributes.value),
  ).toEqual(["a", "b"]);
});

it("resolves prefix scope and keeps built-in, recursive and unresolved reference edges distinct", () => {
  const file = schema();
  const graph = linkSchemas([file]);
  const root = file.nodes.find((n) => n.attributes.name === "root")!;
  const record = file.nodes.find((n) => n.attributes.name === "Record")!;
  expect(graph).toContainEqual({
    from: root.id,
    property: "type",
    name: "{urn:demo}Record",
    to: record.id,
  });
  expect(graph).toContainEqual(
    expect.objectContaining({ property: "ref", to: root.id }),
  );
  expect(graph).toContainEqual(
    expect.objectContaining({
      property: "ref",
      name: "{urn:local}override",
      to: "unresolved",
    }),
  );
  expect(
    graph
      .filter((e) => e.property === "memberTypes")
      .map((e) => [e.name, e.to]),
  ).toEqual([
    ["{http://www.w3.org/2001/XMLSchema}boolean", "builtin"],
    ["{urn:other}Flag", "unresolved"],
  ]);
  expect(graph.some((e) => e.name === "{urn:other}ID")).toBe(true);
  expect(() => schema(fixture.replace("m:ID", "unknown:ID"))).toThrow(/prefix/);
  expect(() => schema("<!DOCTYPE foo>" + fixture)).toThrow(/DOCTYPE/);
  expect(() => schema("<schema/>")).toThrow(/schema/);
});

it("links across schemas and rejects duplicate global identifiers in the same symbol space", () => {
  const other = readSchema(
    { ...source, file: "other.xsd" },
    `<x:schema xmlns:x="http://www.w3.org/2001/XMLSchema" targetNamespace="urn:other">
 <x:simpleType name="ID"><x:restriction base="x:string"/></x:simpleType>
 <x:element name="ID" type="x:string"/>
 </x:schema>`,
  );
  expect(linkSchemas([schema(), other])).toContainEqual(
    expect.objectContaining({ name: "{urn:other}ID", to: other.nodes[1].id }),
  );
  expect(() => linkSchemas([schema(), schema()])).toThrow(/Duplicate/);
});

it("checks hashes before opening the ZIP, compares independent counts and orders schema files by name", () => {
  const bytes = zipSync({
    "Bundle-XMLSchema.zip": zipSync({
      "z.xsd": strToU8(fixture),
      "a.xsd": strToU8(fixture),
    }),
  });
  const files = [
    { ...schema(), file: "a.xsd" },
    { ...schema(), file: "z.xsd" },
  ];
  const pin = {
    part: 1,
    sha256: fingerprint(bytes),
    archive: "Bundle-XMLSchema.zip",
    schemas: 2,
    nodes: files[0].nodes.length * 2,
    counts: countDigest(files),
  };
  const result = inspectArchive(bytes, pin);
  expect(result.map((f) => f.file)).toEqual(["a.xsd", "z.xsd"]);
  expect(() => inspectArchive(new Uint8Array([0]), pin)).toThrow(/SHA-256/);
  for (const change of [{ schemas: 1 }, { nodes: 0 }, { counts: "wrong" }])
    expect(() => inspectArchive(bytes, { ...pin, ...change })).toThrow(
      /inventory/,
    );
  expect(() => inspectArchive(bytes, { ...pin, archive: "other.zip" })).toThrow(
    /archive/,
  );
});

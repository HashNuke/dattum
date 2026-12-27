import { expect, it } from "vitest";
import { readSchema } from "./schema.js";
import {
  extensionDeclarations,
  collectReport,
  checkSummary,
  summary,
  sources,
} from "./report.js";

const mockSchema = (part: number) =>
  readSchema(
    { part, sha256: String(part).repeat(64), file: "sml.xsd" },
    `<s:schema xmlns:s="http://www.w3.org/2001/XMLSchema" targetNamespace="urn:${part}" xmlns="urn:${part}">
 <s:complexType name="CT_Cell"><s:attribute name="t" type="ST_CellType" default="n"/></s:complexType>
 <s:simpleType name="ST_CellType"><s:restriction base="s:string">
   <s:enumeration value="n"/>${part === 1 ? '<s:enumeration value="d"/>' : ""}
 </s:restriction></s:simpleType>
 ${part === 4 ? '<s:complexType name="CT_LegacyDrawing"/>' : ""}
</s:schema>`,
  );

it("separates inventories from evidence and includes both dialects and packaging", () => {
  expect(sources.map((s) => [s.part, s.schemas, s.nodes])).toEqual([
    [1, 21, 13202],
    [2, 4, 89],
    [3, 0, 0],
    [4, 26, 14604],
  ]);
  expect(() => collectReport(() => new Uint8Array([0]))).toThrow(/SHA-256/);
  const a = summary([mockSchema(1), mockSchema(4)]);
  expect(a.strict.namespace).toBe("urn:1");
  expect(a.strict.examples.map((e) => e.name)).toContain("CT_Cell");
  expect(
    a.strict.examples
      .find((e) => e.name === "ST_CellType")
      ?.fields.map((f) => f.name),
  ).toEqual(["n", "d"]);
  expect(
    a.transitional.examples
      .find((e) => e.name === "ST_CellType")
      ?.fields.map((f) => f.name),
  ).toEqual(["n"]);
  expect(a.transitional.only).toEqual(["CT_LegacyDrawing"]);
  expect(a.strict.only).toEqual([]);
  expect(a.common).toBe(2);
  expect(
    a.strict.examples.find((e) => e.name === "CT_Cell")?.fields[0],
  ).toMatchObject({ name: "t", default: "n", type: "{urn:1}ST_CellType" });
  expect(JSON.stringify(a)).not.toContain("verified");
});

it("rejects stale browser counts, artifact hashes and examples after regeneration", () => {
  const sample = summary([mockSchema(1), mockSchema(4)]);
  expect(() => checkSummary(sample, JSON.stringify(sample))).not.toThrow();
  for (const mutate of [
    (copy: typeof sample) => copy.common++,
    (copy: typeof sample) => (copy.sources[0].sha256 = "0".repeat(64)),
    (copy: typeof sample) => copy.strict.examples.pop(),
  ]) {
    const copy = structuredClone(sample);
    mutate(copy);
    expect(() => checkSummary(sample, JSON.stringify(copy))).toThrow(/stale/);
  }
});

const folder = process.env.DATTAM_XSD_DIR;
it.skipIf(!folder)(
  "regenerates identical full records from the independently pinned standards archives",
  async () => {
    const { readFileSync } = await import("node:fs");
    const build = () =>
      collectReport((file) => readFileSync(folder + "/" + file));
    const first = build();
    expect(first.schemas.length).toBe(51);
    expect(first.extensions).toHaveLength(136);
    for (const part of [1, 4]) {
      const entries = first.extensions.filter((s) => s.part === part);
      expect(entries).toHaveLength(68);
      expect(new Set(entries.map((s) => s.id)).size).toBe(68);
      expect(
        entries.filter((s) => s.owner.endsWith("}CT_Worksheet")),
      ).toHaveLength(1);
    }
    expect(first.schemas.reduce((n, f) => n + f.nodes.length, 0)).toBe(27895);
    expect(JSON.stringify(build())).toEqual(JSON.stringify(first));
    const sample = summary(first.schemas);
    expect(sample.common).toBeGreaterThan(400);
    expect(sample.transitional.only).toEqual([
      "CT_LegacyDrawing",
      "ST_UnsignedShortHex",
    ]);
    expect(() =>
      checkSummary(
        sample,
        readFileSync(
          new URL("../src/schema-summary.json", import.meta.url),
          "utf8",
        ),
      ),
    ).not.toThrow();
  },
  60000,
);

it("retains a referenced attribute's own type and each enclosing constraint", () => {
  const source = { part: 4, sha256: "4".repeat(64), file: "sml.xsd" };
  const a = readSchema(
    source,
    `<s:schema xmlns:s="http://www.w3.org/2001/XMLSchema" targetNamespace="urn:4" xmlns:r="urn:rel">
    <s:complexType name="CT_Sheet"><s:attribute ref="r:id" use="required"/></s:complexType>
    <s:complexType name="CT_Font"><s:choice maxOccurs="unbounded"><s:element name="b" type="s:boolean"/></s:choice></s:complexType>
    <s:simpleType name="ST_UnsignedShortHex"><s:restriction base="s:hexBinary"><s:length value="2"/></s:restriction></s:simpleType>
  </s:schema>`,
  );
  const rel = readSchema(
    { ...source, file: "shared.xsd" },
    `<s:schema xmlns:s="http://www.w3.org/2001/XMLSchema" targetNamespace="urn:rel" xmlns="urn:rel">
    <s:attribute name="id" type="ST_RelationshipId"/>
  </s:schema>`,
  );
  const sample = summary([mockSchema(1), a, rel]).transitional.examples;
  expect(sample[0].fields[0]).toMatchObject({
    name: "r:id",
    ref: "{urn:rel}id",
    type: "{urn:rel}ST_RelationshipId",
    use: "required",
  });
  expect(sample[1].context).toMatchObject([
    { kind: "choice", max: "unbounded" },
  ]);
  expect(sample[2].context).toMatchObject([
    {
      kind: "restriction",
      base: "{http://www.w3.org/2001/XMLSchema}hexBinary",
    },
  ]);
  expect(
    summary([mockSchema(1), a]).transitional.examples[0].fields[0].type,
  ).toBeUndefined();
});

it("joins only qualified extension-list declarations to their owning schema and path", () => {
  const local = (part: number) =>
    readSchema(
      { part, sha256: String(part).repeat(64), file: "sml.xsd" },
      `<s:schema xmlns:s="http://www.w3.org/2001/XMLSchema" targetNamespace="urn:${part}" xmlns="urn:${part}" elementFormDefault="qualified" xmlns:f="urn:other">
    <s:complexType name="CT_Worksheet"><s:sequence>
      <s:element name="extLst" type="CT_ExtensionList"/>
      <s:element name="extLst" type="CT_ExtensionList" form="unqualified"/>
      <s:element name="extLst" type="f:CT_ExtensionList"/>
      <s:element name="ext" type="CT_ExtensionList"/>
    </s:sequence></s:complexType>
    </s:schema>`,
    );
  const first = local(1),
    other = local(4);
  const links = extensionDeclarations([first, other]);
  expect(links).toHaveLength(2);
  expect(links[0]).toEqual({
    part: 1,
    declaration: "{urn:1}extLst",
    owner: "{urn:1}CT_Worksheet",
    id: first.nodes[3].id,
    path: first.nodes[3].path,
  });
  expect(links[1].id).not.toEqual(links[0].id);
  expect(summary([first, other]).strict.extensions).toEqual({
    count: 1,
    worksheet: links[0],
  });
});

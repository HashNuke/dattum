import { createHash } from "node:crypto";
import { readFileSync } from "node:fs";
import { expect, it } from "vitest";
import { strFromU8, unzipSync } from "fflate";

const profiles = ["strict", "transitional"] as const;
const markup = {
  strict: "http://purl.oclc.org/ooxml/spreadsheetml/main",
  transitional: "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
};
const rel = {
  strict: "http://purl.oclc.org/ooxml/officeDocument/relationships",
  transitional:
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
};
type Profile = (typeof profiles)[number];
const fixture = (profile: Profile) =>
  new Uint8Array(
    readFileSync(
      new URL("./fixtures/dialect-" + profile + ".xlsx", import.meta.url),
    ),
  );
const workbook = "xl/workbook.xml";
const worksheet = "xl/worksheets/sheet1.xml";
const styles = "xl/styles.xml";
const strings = "xl/sharedStrings.xml";
const root = "_rels/.rels";
const links = "xl/_rels/workbook.xml.rels";

it.each(profiles)(
  "checks %s source identities before interpreting the cells",
  (profile) => {
    const raw = unzipSync(fixture(profile));
    expect(createHash("sha256").update(fixture(profile)).digest("hex")).toBe(
      profile === "strict"
        ? "0f1ff1766311d3cef0ef5f45f05be3371202ebcf4477605d64ef2957ac6f2cc7"
        : "3e945a4f2d6048503c9ab362d74480cb63aefef2177ebd3aed468b42c68ac021",
    );
    expect(Object.keys(raw).sort()).toEqual(
      [
        workbook,
        worksheet,
        styles,
        strings,
        links,
        root,
        "[Content_Types].xml",
      ].sort(),
    );
    expect(strFromU8(raw[root])).toContain(
      'Type="' + rel[profile] + '/officeDocument"',
    );
    expect(strFromU8(raw[workbook])).toContain('conformance="' + profile + '"');
    expect(strFromU8(raw[workbook])).toContain(
      profile === "strict" ? 'via:id="first"' : 'r:id="first"',
    );
    for (const name of ["worksheet", "styles", "sharedStrings"])
      expect(strFromU8(raw[links])).toContain(
        'Type="' + rel[profile] + "/" + name + '"',
      );
    for (const part of [workbook, worksheet, strings, styles])
      expect(strFromU8(raw[part])).toContain('xmlns="' + markup[profile] + '"');
  },
);

import { readFileSync } from "node:fs";
import { expect, it } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { openPackage } from "./src/opc.js";
import { decodeXlsx } from "./src/import.js";
import { strict, transitional } from "./src/vocabulary.js";
import { pkgNS, relationships } from "./src/xml.js";

const sheet = "xl/worksheets/sheet1.xml",
  rels = "xl/worksheets/_rels/sheet1.xml.rels";
const target = "https://example.invalid/private-source?query=hidden";
function parts(dialect = "strict") {
  return unzipSync(
    new Uint8Array(
      readFileSync(
        new URL("./fixtures/dialect-" + dialect + ".xlsx", import.meta.url),
      ),
    ),
  );
}
function append(data: ReturnType<typeof parts>, path: string, xml: string) {
  data[path] = strToU8(
    strFromU8(data[path]).replace(/<\/\w+>\s*$/, (s) => xml + s),
  );
}
function external(type: string) {
  return (
    '<Relationship Id="click" Type="' +
    type +
    '" TargetMode="External" Target="' +
    target +
    '"/>'
  );
}
function attach(data: ReturnType<typeof parts>, link: string) {
  data[rels] = strToU8(
    '<Relationships xmlns="' + pkgNS + '">' + link + "</Relationships>",
  );
}
it.each([strict, transitional])(
  "retains a worksheet hyperlink as an inert %o observation",
  async (profile) => {
    const data = parts(profile.dialect);
    attach(data, external(profile.relNS + "/hyperlink"));
    append(
      data,
      sheet,
      '<hyperlinks xmlns:r="' +
        profile.relNS +
        '"><hyperlink ref="A1" r:id="click"/></hyperlinks>',
    );
    const entries = new Map(Object.entries(data));
    expect(relationships(entries, rels).get("click")).toEqual({
      mode: "external",
      type: profile.relNS + "/hyperlink",
    });
    const pkg = openPackage(entries);
    expect(pkg.external).toEqual([
      { id: "click", owner: sheet, kind: "hyperlink" },
    ]);
    const result = await decodeXlsx(zipSync(data));
    expect(result.blocked).toEqual([]);
    expect(result.warnings.join(" ")).toMatch(/hyperlinks.*omitted/i);
    expect(JSON.stringify(result)).not.toContain("example.invalid");
  },
);
it.each([
  "workbook",
  "styles",
  "root",
  "image",
  "other dialect",
  "unknown",
  "externalLink",
  "package",
  "worksheet",
  "unused sheet",
])("refuses an external relationship from %s", async (bad) => {
  const data = parts();
  const hyperlink = external(strict.relNS + "/hyperlink");
  if (bad === "workbook" || bad === "root")
    append(
      data,
      bad === "root" ? "_rels/.rels" : "xl/_rels/workbook.xml.rels",
      hyperlink,
    );
  else if (bad === "styles") {
    attach(data, hyperlink);
    data["xl/_rels/styles.xml.rels"] = data[rels];
    delete data[rels];
  } else if (bad === "unused sheet") {
    attach(data, hyperlink);
    data["xl/worksheets/other.xml"] = data[sheet];
    const xml = strFromU8(data["[Content_Types].xml"]);
    append(
      data,
      "[Content_Types].xml",
      xml
        .match(/<Override [^>]+sheet1\.xml[^>]+\/>/)![0]
        .replace("sheet1.xml", "other.xml"),
    );
    data["xl/worksheets/_rels/other.xml.rels"] = data[rels];
    delete data[rels];
  } else
    attach(
      data,
      external(
        bad === "other dialect"
          ? transitional.relNS + "/hyperlink"
          : bad === "unknown"
            ? "urn:demo:hyperlink"
            : strict.relNS + "/" + bad,
      ),
    );
  await expect(decodeXlsx(zipSync(data))).rejects.toMatchObject({
    code: "unsupported",
  });
});
it("checks duplicate identities across internal and external references", async () => {
  const data = parts();
  attach(
    data,
    external(strict.relNS + "/hyperlink") +
      '<Relationship Id="click" Type="urn:test" Target="../styles.xml"/>',
  );
  await expect(decodeXlsx(zipSync(data))).rejects.toMatchObject({
    code: "conflict",
  });
});
it("flags internal worksheet hyperlinks without resolving them as a resource", async () => {
  const data = parts();
  append(
    data,
    sheet,
    '<hyperlinks><hyperlink ref="A1" location="Orders!B1"/></hyperlinks>',
  );
  expect((await decodeXlsx(zipSync(data))).warnings.join(" ")).toMatch(
    /hyperlinks.*omitted/i,
  );
});

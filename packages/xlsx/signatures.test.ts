import { readFileSync } from "node:fs";
import { expect, it } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { decodeXlsx } from "./src/import.js";
import { openPackage } from "./src/opc.js";
import { pkgNS } from "./src/xml.js";

const source = new Uint8Array(
  readFileSync(new URL("./fixtures/dialect-strict.xlsx", import.meta.url)),
);
const mime = "application/vnd.openxmlformats-package.digital-signature-";
const type = pkgNS + "/digital-signature/";
// Structural markers only. No signing material or assertion of authenticity.
function marker(path: string, contentType: string, relation?: string) {
  const data = unzipSync(source);
  data[path] = new Uint8Array();
  const types = "[Content_Types].xml",
    root = "_rels/.rels";
  data[types] = strToU8(
    strFromU8(data[types]).replace(
      "</Types>",
      '<Override PartName="/' +
        path +
        '" ContentType="' +
        contentType +
        '"/></Types>',
    ),
  );
  if (relation)
    data[root] = strToU8(
      strFromU8(data[root]).replace(
        "</Relationships>",
        '<Relationship Id="marker" Type="' +
          relation +
          '" Target="' +
          path +
          '"/></Relationships>',
      ),
    );
  return data;
}
it.each([
  ["_XMLSignatures/sig1.xml", "application/xml"],
  ["other/location.bin", mime + "origin"],
  ["other/location.bin", mime + "certificate"],
  ["other/location.bin", mime + "XMLSIGNATURE+xml"],
  ["other/location.bin", "application/xml", type + "origin"],
  ["other/location.bin", "application/xml", type + "signature"],
  ["other/location.bin", "application/xml", type + "certificate"],
])(
  "retains the original when a package signature marker is observed at %s with %s and %s",
  async (path, contentType, relation) => {
    const files = marker(path, contentType, relation);
    expect(openPackage(new Map(Object.entries(files))).signatureParts).toEqual(
      new Set([path]),
    );
    const decoded = await decodeXlsx(zipSync(files));
    expect(decoded.blocked.join(" ")).toMatch(/signature.*original/i);
    expect(decoded.blocked.join(" ")).not.toMatch(/valid|verified/i);
  },
);
it("does not mistake a user-named attachment for signature evidence", async () => {
  const files = marker(
    "other/signature.xml",
    "application/xml",
    "urn:vendor:digital-signature/signature",
  );
  expect((await decodeXlsx(zipSync(files))).blocked).toEqual([]);
});

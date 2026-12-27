import type { XlsxObservedPart as PartLink } from "./part-types.js";
import { asciiLower, indexNames } from "./part-name.js";
import { InputIssue } from "./input-issue.js";
import {
  attribute,
  packageAttributes,
  pkgNS,
  relationships,
  scan,
  typesNS,
  type Parts,
} from "./xml.js";

import { strict, transitional, type Vocabulary } from "./vocabulary.js";
const markup = "application/vnd.openxmlformats-officedocument.spreadsheetml.";
const relMime = "application/vnd.openxmlformats-package.relationships+xml";
const manifest = "[Content_Types].xml";
// Part 2, Tables E.2 and E.3. Treat any one of the package markers conservatively.
// These checks never attempt to verify a signature.
const signatureTypes = new Set(
  ["certificate", "origin", "xmlsignature+xml"].map(
    (s) => "application/vnd.openxmlformats-package.digital-signature-" + s,
  ),
);
export const signatureLinks: ReadonlySet<string> = new Set(
  ["certificate", "origin", "signature"].map(
    (s) => pkgNS + "/digital-signature/" + s,
  ),
);
const known = new Set([
  "officeDocument",
  "worksheet",
  "styles",
  "sharedStrings",
  "table",
  "pivotTable",
  "pivotCacheDefinition",
  "pivotCacheRecords",
]);
const active =
  /vbaProject|externalLink|connections|embeddings|macrosheet|oleObject|activeX|macroEnabled/i;

// Part 2 §6.2.3 permits parameters on non-OPC types. Validate defaults
// even when unused, then classify content only after override selection.
const token = "[!#$%&'*+.^_~|`0-9A-Za-z-]+";
const parameter =
  String.raw`[ \t]*;[ \t]*` +
  token +
  "=(?:" +
  token +
  String.raw`|"(?:[^"\\\r\n]|\\[^\r\n])*")`;
const mediaType = new RegExp(
  "^" + token + "/" + token + "(?:" + parameter + ")*$",
);
function checkActive(value: string) {
  if (active.test(value))
    throw new InputIssue(
      "unsupported",
      "Active or linked workbook content is unsupported",
    );
}
function assign(map: Map<string, string>, key: string, type: string) {
  if (map.size >= 4096)
    throw new InputIssue("limit", "Too many package type declarations");
  if (map.has(key))
    throw new InputIssue("conflict", "Duplicate part content type");
  // A single default can be inherited by every part. Bound its displayed
  // type and subtype together, independently from optional parameters.
  if (type.split(";", 1)[0].trim().length > 255)
    throw new InputIssue("limit", "Media type label exceeds limit");
  if (!mediaType.test(type) || type.split(";", 1)[0].includes("*"))
    throw Error("Invalid part content type");
  map.set(key, type);
}

function contentTypes(
  parts: Parts,
  names: ReturnType<typeof indexNames>,
  charge: (length: number) => void,
) {
  const defaults = new Map<string, string>(),
    types = new Map<string, string>();
  scan(parts, manifest, typesNS, "Types", (path, tag) => {
    if (path === "Types") return packageAttributes(tag);
    packageAttributes(
      tag,
      "ContentType",
      path === "Types/Default" ? "Extension" : "PartName",
    );
    const type = attribute(tag, "ContentType");
    charge(type.length);
    if (path === "Types/Default") {
      const ext = attribute(tag, "Extension");
      if (/[./\\\s]/.test(ext)) throw Error("Invalid part extension");
      charge(ext.length);
      assign(defaults, asciiLower(ext), type);
    } else if (path === "Types/Override") {
      const ref = attribute(tag, "PartName");
      charge(ref.length);
      const file = ref.startsWith("/") && names.entry(ref.slice(1));
      if (!file) throw Error("Expected an existing part for content type");
      assign(types, file, type);
    } else throw Error("Invalid part type declaration");
  });
  for (const file of parts.keys()) {
    if (file === manifest || file.endsWith("/")) continue;
    checkActive(file);
    const ext = /\.([^./]+)$/.exec(file)?.[1];
    const type = types.get(file) ?? (ext && defaults.get(asciiLower(ext)));
    if (!type) throw Error("Missing part content type");
    checkActive(type.split(";", 1)[0]);
    types.set(file, type);
  }
  return types;
}

/** OPC relationships use a shared vocabulary. The officeDocument relationship
 * selects the markup vocabulary, which must agree with the consumed roots. */
export function openPackage(parts: Parts) {
  const names = indexNames(parts.keys());
  // Bound character storage independently of entry count and expansion.
  // Charge before retaining a declaration or relationship, across owners.
  let remaining = 12 * 1024 * 1024;
  function charge(length: number) {
    remaining -= length;
    if (remaining < 0)
      throw new InputIssue("limit", "Package metadata exceeds limit");
  }
  for (const name of parts.keys()) charge(name.length);
  const types = contentTypes(parts, names, charge);
  const links = new Map<string, Map<string, PartLink>>();
  const signatureParts = new Set<string>();
  const external: { owner: string; id: string; kind: "hyperlink" }[] = [];
  const pending: { id: string; owner: string; type: string }[] = [];
  const relationshipOwners = new Map<string, string>();
  let count = 0;
  let profile: Vocabulary | undefined;
  let workbook: PartLink | undefined;
  for (const [file, mime] of types) {
    if (
      /^_xmlsignatures\//i.test(file) ||
      signatureTypes.has(asciiLower(mime.split(";", 1)[0].trim()))
    )
      signatureParts.add(file);
    const owner = names.owner(file);
    if ((owner !== undefined) !== (asciiLower(mime) === relMime))
      throw new InputIssue("conflict", "Invalid relationship part type");
    if (owner === undefined) continue;
    const outgoing = new Map<string, PartLink>();
    links.set(owner, outgoing);
    relationshipOwners.set(file, owner);
    for (const [id, ref] of relationships(parts, file, 65536 - count, charge)) {
      count++;
      const { type } = ref;
      checkActive(type);
      if (ref.mode === "external") {
        if (
          type !== strict.relNS + "/hyperlink" &&
          type !== transitional.relNS + "/hyperlink"
        )
          throw new InputIssue(
            "unsupported",
            "Unsupported external relationship",
          );
        pending.push({ id, owner, type });
        continue;
      }
      if (
        type === strict.relNS + "/package" ||
        type === transitional.relNS + "/package"
      )
        throw new InputIssue(
          "unsupported",
          "Embedded packages are unsupported",
        );
      const path = names.resolve(owner, ref.target);
      if (!path) throw Error("Missing relationship target part");
      const link = { id, owner, path, type, contentType: types.get(path)! };
      outgoing.set(id, link);
      if (signatureLinks.has(type)) signatureParts.add(path);
      const dialect = [strict, transitional].find(
        (p) => type === p.relNS + "/officeDocument",
      );
      if (dialect) {
        if (owner || workbook)
          throw new InputIssue(
            "conflict",
            "Conflicting workbook relationships",
          );
        profile = dialect;
        workbook = link;
      }
    }
  }
  if (!profile || !workbook) throw Error("Expected an XLSX workbook");
  const opposite = profile === strict ? transitional : strict;
  for (const group of links.values()) {
    for (const link of group.values()) {
      if (link.type.startsWith(opposite.relNS + "/"))
        throw new InputIssue(
          "conflict",
          "Mixed spreadsheet relationship dialects",
        );
      if (!link.type.startsWith(profile.relNS + "/")) continue;
      const name = link.type.slice(profile.relNS.length + 1);
      const mime = name === "officeDocument" ? "sheet.main" : name;
      if (
        known.has(name) &&
        asciiLower(link.contentType) !== asciiLower(markup + mime + "+xml")
      )
        throw new InputIssue(
          "conflict",
          "Relationship and part content type disagree",
        );
    }
  }
  if (pending.length) {
    const sheetPaths = new Set(
      [...(links.get(workbook.path)?.values() ?? [])]
        .filter((link) => link.type === profile.relNS + "/worksheet")
        .map((link) => link.path),
    );
    for (const { id, owner, type } of pending) {
      if (type !== profile.relNS + "/hyperlink" || !sheetPaths.has(owner))
        throw new InputIssue(
          "unsupported",
          "Unsupported external hyperlink owner or dialect",
        );
      external.push({ id, owner, kind: "hyperlink" });
    }
  }
  return {
    profile,
    workbook,
    links,
    types,
    external,
    relationshipOwners,
    signatureParts,
  };
}

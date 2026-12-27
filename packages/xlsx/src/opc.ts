import { asciiLower, indexNames } from "./part-name.js";
import { InputIssue } from "./input-issue.js";
import {
  attribute,
  packageAttributes,
  relationships,
  relNS,
  scan,
  sheetNS,
  typesNS,
  type Parts,
} from "./xml.js";

export const transitional = Object.freeze({
  dialect: "transitional",
  sheetNS,
  relNS,
} as const);
export const strict = Object.freeze({
  dialect: "strict",
  sheetNS: "http://purl.oclc.org/ooxml/spreadsheetml/main",
  relNS: "http://purl.oclc.org/ooxml/officeDocument/relationships",
} as const);
export type Vocabulary = typeof transitional | typeof strict;

const markup = "application/vnd.openxmlformats-officedocument.spreadsheetml.";
const relMime = "application/vnd.openxmlformats-package.relationships+xml";
const manifest = "[Content_Types].xml";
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

/** An internal relationship carries the actual ZIP name and its declared MIME.
 * Owner and relationship identifier form a pair, since IDs are file-local. */
export type PartLink = Readonly<{
  owner: string;
  id: string;
  path: string;
  type: string;
  contentType: string;
}>;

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
  if (!mediaType.test(type) || type.split(";", 1)[0].includes("*"))
    throw Error("Invalid part content type");
  map.set(key, type);
}

function contentTypes(parts: Parts, names: ReturnType<typeof indexNames>) {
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
    if (path === "Types/Default") {
      const ext = attribute(tag, "Extension");
      if (/[./\\\s]/.test(ext)) throw Error("Invalid part extension");
      assign(defaults, asciiLower(ext), type);
    } else if (path === "Types/Override") {
      const ref = attribute(tag, "PartName");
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
  const types = contentTypes(parts, names);
  const links = new Map<string, Map<string, PartLink>>();
  let count = 0;
  let profile: Vocabulary | undefined;
  let workbook: PartLink | undefined;
  for (const [file, mime] of types) {
    const owner = names.owner(file);
    if ((owner !== undefined) !== (asciiLower(mime) === relMime))
      throw new InputIssue("conflict", "Invalid relationship part type");
    if (owner === undefined) continue;
    const outgoing = new Map<string, PartLink>();
    links.set(owner, outgoing);
    for (const [id, { type, target }] of relationships(
      parts,
      file,
      65536 - count,
    )) {
      count++;
      checkActive(type);
      if (
        type === strict.relNS + "/package" ||
        type === transitional.relNS + "/package"
      )
        throw new InputIssue(
          "unsupported",
          "Embedded packages are unsupported",
        );
      const path = names.resolve(owner, target);
      if (!path) throw Error("Missing relationship target part");
      const link = { id, owner, path, type, contentType: types.get(path)! };
      outgoing.set(id, link);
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
  return { profile, workbook, links, types };
}

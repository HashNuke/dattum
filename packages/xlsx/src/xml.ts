import { NC_NAME_RE } from "xmlchars/xmlns/1.0/ed3.js";
import { InputIssue } from "./input-issue.js";
import { SaxesParser, type SaxesTagNS } from "saxes";

import { strict, transitional } from "./vocabulary.js";
import { markupCheck } from "./markup.js";
export { sheetNS, relNS } from "./vocabulary.js";
export const pkgNS =
  "http://schemas.openxmlformats.org/package/2006/relationships";
export const typesNS =
  "http://schemas.openxmlformats.org/package/2006/content-types";
export type Parts = Map<string, Uint8Array>;
export function attribute(tag: SaxesTagNS, key: string) {
  const value = tag.attributes[key]?.value;
  if (!value) throw Error("Missing " + key + " on " + tag.local);
  return value;
}

/** Match complete paths in the requested namespace. Extension elements cannot masquerade as cells. */
export function scan(
  parts: Parts,
  file: string,
  namespace: string,
  root: string,
  open: (path: string, tag: SaxesTagNS) => void,
  close?: (path: string, text: string) => void,
) {
  const bytes = parts.get(file);
  if (!bytes) throw Error("Missing workbook part " + file);
  const parser = new SaxesParser({ xmlns: true });
  // Optional features may fall back on an unsupported layout. Broken XML
  // anywhere in a consumed part must still fail the entire import.
  function malformed(): never {
    throw new InputIssue("corrupt", "Invalid package XML");
  }
  parser.on("error", malformed);
  const vocabulary =
    namespace === strict.sheetNS
      ? strict
      : namespace === transitional.sheetNS
        ? transitional
        : undefined;
  const check =
    vocabulary && markupCheck(vocabulary, (prefix) => parser.resolve(prefix));
  const stack: string[] = [];
  // Keep only the last path per depth. Sibling cells and rows reuse it.
  // The parent and local name must both match, including ignored namespaces.
  const paths: { parent: string; name: string; path: string }[] = [];
  let text = "";
  parser.on("doctype", () => {
    throw new InputIssue("unsupported", "DOCTYPE is unsupported");
  });
  parser.on("opentag", (tag) => {
    if (["v", "f", "t"].includes(stack.at(-1) ?? ""))
      throw Error("Nested XML inside a cell value");
    const attrs = Object.values(tag.attributes);
    if (
      stack.length >= 48 ||
      tag.local.length > 256 ||
      attrs.some((a) => a.value.length > 32767)
    )
      throw new InputIssue("limit", "XML limits exceeded");
    check?.(tag, attrs, stack);
    if (!stack.length && (tag.uri !== namespace || tag.local !== root))
      malformed();
    const depth = stack.length;
    const name = tag.uri === namespace ? tag.local : "?";
    const parent = depth ? paths[depth - 1].path : "";
    let entry = paths[depth];
    if (!entry) entry = paths[depth] = { parent: "", name: "", path: "" };
    if (entry.name !== name || entry.parent !== parent) {
      entry.name = name;
      entry.parent = parent;
      entry.path = depth ? parent + "/" + name : name;
    }
    stack.push(name);
    text = "";
    open(entry.path, tag);
  });
  const append = (value: string) => {
    text += value;
    if (text.length > 32767 * 7)
      throw new InputIssue("limit", "XML text limit exceeded");
  };
  parser.on("text", append);
  parser.on("cdata", append);
  parser.on("closetag", () => {
    close?.(paths[stack.length - 1].path, text);
    stack.pop();
    text = "";
  });
  // ECMA-376 Part 2 §6 allows UTF-8 or UTF-16. The UTF-16 BOM fixes
  // byte order. A declaration cannot silently change the decoder.
  const encoding =
    bytes[0] === 255 && bytes[1] === 254
      ? "utf-16le"
      : bytes[0] === 254 && bytes[1] === 255
        ? "utf-16be"
        : "utf-8";
  const decoder = new TextDecoder(encoding, { fatal: true });
  function decode(chunk?: Uint8Array) {
    try {
      return decoder.decode(chunk, { stream: !!chunk });
    } catch {
      return malformed();
    }
  }
  parser.on("xmldecl", (declaration) => {
    if (!declaration.encoding) return;
    const label = declaration.encoding.toLowerCase();
    if (label !== "utf-8" && label !== "utf-16")
      throw new InputIssue("unsupported", "Unsupported package XML encoding");
    if ((label === "utf-8") !== (encoding === "utf-8"))
      throw new InputIssue(
        "corrupt",
        "XML declaration does not match the byte encoding",
      );
  });
  // Feed an ASCII-compatible declaration before decoding any body bytes.
  // Otherwise the first non-UTF-8 character can mask an unsupported label.
  const prologEnd = encoding === "utf-8" ? bytes.indexOf(62) + 1 : 0;
  let offset = 0;
  const feed = (until: number) => {
    parser.write(decode(bytes.subarray(offset, until)));
    offset = until;
  };
  for (let i = 0; i < bytes.length; i += 65536) {
    const until = Math.min(i + 65536, bytes.length);
    if (prologEnd > i && prologEnd < until) feed(prologEnd);
    feed(until);
  }
  parser.write(decode()).close();
}

/** These package streams do not share the spreadsheet extension rules.
 * The manifest has no compatibility processing. Be conservative about
 * relationship extensions until the package processor can select them. */
export function packageAttributes(tag: SaxesTagNS, ...allowed: string[]) {
  for (const a of Object.values(tag.attributes)) {
    if (
      a.uri !== "http://www.w3.org/2000/xmlns/" &&
      (a.uri || !allowed.includes(a.local))
    )
      throw new InputIssue(
        "unsupported",
        "Unsupported package XML attribute on " + tag.local,
      );
  }
}

export function relationships(
  parts: Parts,
  file: string,
  remaining = 65536,
  charge?: (length: number) => void,
) {
  const map = new Map<
    string,
    | { mode: "internal"; type: string; target: string }
    | { mode: "external"; type: string }
  >();
  scan(parts, file, pkgNS, "Relationships", (path, tag) => {
    if (path === "Relationships") return packageAttributes(tag);
    packageAttributes(tag, "Id", "Target", "TargetMode", "Type");
    if (path !== "Relationships/Relationship")
      throw new InputIssue("unsupported", "Unsupported relationship");
    if (map.size >= remaining)
      throw new InputIssue("limit", "Too many package relationships");
    const id = attribute(tag, "Id"),
      type = attribute(tag, "Type"),
      target = attribute(tag, "Target");
    if (id.length > 256 || type.length > 2048)
      throw new InputIssue("limit", "Relationship metadata exceeds limit");
    charge?.(id.length + type.length + target.length);
    if (map.has(id))
      throw new InputIssue("conflict", "Duplicate relationship identifier");
    if (!NC_NAME_RE.test(id))
      throw new InputIssue("corrupt", "Invalid relationship identifier");
    // External targets never enter the graph. The owner and dialect are
    // checked later since the package root may be the last ZIP entry.
    if (tag.attributes.TargetMode?.value === "External") {
      map.set(id, { mode: "external", type });
      return;
    }
    if (
      (tag.attributes.TargetMode &&
        tag.attributes.TargetMode.value !== "Internal") ||
      /[:\\?#]/.test(target) ||
      target.startsWith("//")
    )
      throw new InputIssue(
        "unsupported",
        "External or ambiguous relationships are unsupported",
      );
    map.set(id, { mode: "internal", type, target });
  });
  return map;
}

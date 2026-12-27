import {
  officeOmissions,
  officeShape,
  type OfficeShape,
  type OfficeOmissions,
} from "./office-metadata.js";
import { NC_NAME_RE } from "xmlchars/xmlns/1.0/ed3.js";
import { InputIssue } from "./input-issue.js";
import { SaxesParser, type SaxesTagNS } from "saxes";

import { strict, transitional } from "./vocabulary.js";
import {
  effects,
  finishAlternative,
  markupCheck,
  type Action,
  type Effects,
} from "./markup.js";
export { sheetNS, relNS } from "./vocabulary.js";
export const pkgNS =
  "http://schemas.openxmlformats.org/package/2006/relationships";
export const typesNS =
  "http://schemas.openxmlformats.org/package/2006/content-types";
export type Parts = Map<string, Uint8Array> & {
  /** Populated for imports only. Part names and count are bounded by the ZIP reader. */
  compatibility?: Map<
    string,
    Effects & { root: string; office: OfficeOmissions }
  >;
};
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
  const changes = effects();
  const office = officeOmissions();
  // Part 2 §6.5.3 gives Relationships only its own namespace. The media
  // types stream (§7.2.3.2.2) disallows compatibility processing entirely.
  const resolve = (prefix: string) => parser.resolve(prefix);
  const project =
    vocabulary || namespace === pkgNS
      ? markupCheck(namespace, vocabulary, changes, office, resolve)
      : undefined;
  let shape: OfficeShape | undefined;
  // Physical depth enforces input limits even for content never emitted.
  // Effective paths and value text advance only on retained tags.
  const raw: Action[] = [];
  let depth = 0,
    roots = 0,
    run = 0;
  // Keep only the last effective path per depth. Siblings reuse it.
  const paths: { parent: string; name: string; path: string }[] = [];
  let text = "";
  parser.on("doctype", () => {
    throw new InputIssue("unsupported", "DOCTYPE is unsupported");
  });
  parser.on("opentag", (tag) => {
    run = 0;
    const attrs = Object.values(tag.attributes);
    if (
      raw.length >= 48 ||
      tag.local.length > 256 ||
      attrs.some((a) => a.value.length > 32767)
    )
      throw new InputIssue("limit", "XML limits exceeded");
    if (depth && namespace === typesNS && tag.uri !== typesNS)
      throw new InputIssue("unsupported", "Unsupported media types element");
    const parent = depth ? paths[depth - 1] : undefined;
    const physical = raw[raw.length - 1];
    const action =
      physical === "drop"
        ? "drop"
        : (project?.(tag, attrs, raw.length, parent?.path ?? "", physical) ??
          "keep");
    raw.push(action);
    // Inspect only an omitted direct child, never a lookalike beneath
    // a promoted, discarded or selected wrapper. Keep the captured raw
    // attributes even when projection has removed directives from tag.
    if (shape) {
      if (!shape.child(raw.length, tag, attrs)) shape = undefined;
    } else if (
      action !== "keep" &&
      raw.length === 2 &&
      parent?.path === root &&
      vocabulary &&
      parts.compatibility
    )
      shape = officeShape(
        root,
        namespace,
        tag,
        attrs,
        typeof action === "object",
        resolve,
      );
    if (action !== "keep") return;
    if (parent && ["v", "f", "t"].includes(parent.name)) malformed();
    if (!depth && (roots++ || tag.uri !== namespace || tag.local !== root))
      malformed();
    const name = tag.uri === namespace ? tag.local : "?";
    const prefix = parent?.path ?? "";
    let entry = paths[depth];
    if (!entry) entry = paths[depth] = { parent: "", name: "", path: "" };
    if (entry.name !== name || entry.parent !== prefix) {
      entry.name = name;
      entry.parent = prefix;
      entry.path = depth ? prefix + "/" + name : name;
    }
    depth++;
    text = "";
    open(entry.path, tag);
  });
  const append = (value: string) => {
    const limit = 32767 * 7;
    // Only the selected branch contributes text. Discard separators
    // belonging directly to the alternative as well as inactive contents.
    const action = raw[raw.length - 1];
    const drop = action === "drop" || typeof action === "object";
    run += value.length;
    if (run > limit || (!drop && text.length + value.length > limit))
      throw new InputIssue("limit", "XML text limit exceeded");
    if (shape && /[^ \t\n\r]/.test(value)) shape = undefined;
    if (drop) return;
    // Both OPC streams have element-only content. Check each surviving
    // chunk before an adjacent link or type declaration can reset it.
    if (depth && namespace !== pkgNS && namespace !== typesNS) text += value;
    else if (/[^ \t\n\r]/.test(value)) malformed();
  };
  parser.on("text", append);
  parser.on("cdata", append);
  parser.on("closetag", () => {
    run = 0;
    const action = raw.pop();
    if (shape && raw.length === 1) {
      shape.finish(office);
      shape = undefined;
    }
    if (typeof action === "object") finishAlternative(action);
    if (action !== "keep") return;
    depth--;
    close?.(paths[depth].path, text);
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
  if (roots !== 1) malformed();
  if (
    parts.compatibility &&
    !parts.compatibility.has(file) &&
    Object.values(changes).some(Boolean)
  )
    parts.compatibility.set(file, { root, office, ...changes });
}

/** Check the original manifest or the effective Relationships attributes.
 * Neither allows xml:base to change the resolution of package targets. */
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

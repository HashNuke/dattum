import { SaxesParser, type SaxesTagNS } from "saxes";

export const sheetNS =
  "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
export const relNS =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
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
  const stack: string[] = [];
  let text = "";
  parser.on("doctype", () => {
    throw Error("DOCTYPE is unsupported");
  });
  parser.on("opentag", (tag) => {
    if (["v", "f", "t"].includes(stack.at(-1) ?? ""))
      throw Error("Nested XML inside a cell value");
    if (!stack.length && (tag.uri !== namespace || tag.local !== root))
      throw Error("Unexpected XML root in " + file);
    if (
      stack.length >= 48 ||
      tag.local.length > 256 ||
      Object.values(tag.attributes).some((a) => a.value.length > 32767)
    )
      throw Error("XML limits exceeded");
    stack.push(tag.uri === namespace ? tag.local : "?");
    text = "";
    open(stack.join("/"), tag);
  });
  const append = (value: string) => {
    text += value;
    if (text.length > 32767 * 7) throw Error("XML text limit exceeded");
  };
  parser.on("text", append);
  parser.on("cdata", append);
  parser.on("closetag", () => {
    close?.(stack.join("/"), text);
    stack.pop();
    text = "";
  });
  const decoder = new TextDecoder("utf-8", { fatal: true });
  for (let i = 0; i < bytes.length; i += 65536)
    parser.write(
      decoder.decode(bytes.subarray(i, i + 65536), { stream: true }),
    );
  parser.write(decoder.decode()).close();
}

export function relationships(parts: Parts, file: string) {
  const map = new Map<string, { type: string; target: string }>();
  scan(parts, file, pkgNS, "Relationships", (path, tag) => {
    if (path === "Relationships") return;
    if (path !== "Relationships/Relationship")
      throw Error("Unsupported relationship");
    const id = attribute(tag, "Id"),
      type = attribute(tag, "Type"),
      target = attribute(tag, "Target");
    if (
      map.has(id) ||
      (tag.attributes.TargetMode &&
        tag.attributes.TargetMode.value !== "Internal") ||
      /[:\\?#]/.test(target) ||
      target.startsWith("//")
    )
      throw Error("External or ambiguous relationships are unsupported");
    map.set(id, { type, target });
  });
  return map;
}

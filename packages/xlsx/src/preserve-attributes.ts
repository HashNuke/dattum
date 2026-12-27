import type { SaxesAttributeNS, SaxesTagNS } from "saxes";
import { requireProfile, type Refusal } from "./preserve-xml.js";

export const compatibilityNamespace =
  "http://schemas.openxmlformats.org/markup-compatibility/2006";
export const officeNamespace =
  "http://schemas.microsoft.com/office/spreadsheetml/";

/** A physical allowlist must check the expanded name, even for an attribute
 * that the compatibility reader removed from the effective document. */
export function checkAttributes(
  tag: SaxesTagNS,
  allowed: readonly string[],
  reason: Refusal,
  foreign?: (attribute: SaxesAttributeNS) => boolean,
) {
  for (const name in tag.attributes) {
    const attr = tag.attributes[name];
    if (attr.uri === "http://www.w3.org/2000/xmlns/") continue;
    requireProfile(
      attr.uri ? foreign?.(attr) : allowed.includes(attr.local),
      reason,
    );
  }
}

export function ignorable(attr: SaxesAttributeNS) {
  return attr.uri === compatibilityNamespace && attr.local === "Ignorable";
}

/** Retain only the namespaces explicitly opted in on the physical root.
 * A later prefix rebinding cannot change the approved namespace URI. */
export function optionalOffice(
  tag: SaxesTagNS,
  namespaces: readonly string[],
  reason: Refusal,
) {
  const selected = new Set<string>();
  const decl = Object.values(tag.attributes).find(ignorable);
  if (decl) {
    // XML S includes exactly four characters. A Unicode prefix may start
    // with e.g. U+FEFF, which JavaScript trim() would erase.
    const prefixes = decl.value.match(/[^ \r\n\t]+/g);
    requireProfile(prefixes, reason);
    for (const prefix of prefixes) {
      const uri = tag.ns[prefix];
      requireProfile(namespaces.includes(uri), reason);
      selected.add(uri);
    }
  }
  return selected;
}

export const identifier =
  /^\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}$/i;

export function whitespace(attr: SaxesAttributeNS) {
  return (
    attr.uri === "http://www.w3.org/XML/1998/namespace" &&
    attr.local === "space" &&
    (attr.value === "preserve" || attr.value === "default")
  );
}

export function indexNumber(s: string) {
  requireProfile(/^\d{1,10}$/.test(s) && Number(s) <= 4294967295, "package");
  return Number(s);
}

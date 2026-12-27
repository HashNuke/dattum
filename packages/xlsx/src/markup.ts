import type { SaxesAttributeNS, SaxesTagNS } from "saxes";
import { extensionOwners } from "./extension-owners.js";
import { InputIssue } from "./input-issue.js";
import { strict, transitional, type Vocabulary } from "./vocabulary.js";

const mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
function unsupported(): never {
  throw new InputIssue(
    "unsupported",
    "Unsupported spreadsheet compatibility markup",
  );
}
function conflict(): never {
  throw new InputIssue("conflict", "Mixed spreadsheet XML dialects");
}

/** Counters belong to one physical part. Multiple consumers can scan a
 * part, so commit them only once after the complete scan has succeeded. */
export function effects() {
  return {
    ignoredElements: 0,
    ignoredAttributes: 0,
    extensions: 0,
    alternatives: 0,
  };
}
export type Effects = ReturnType<typeof effects>;
export type Action = "keep" | "drop" | "unwrap";

/** Project raw start tags to the events the spreadsheet reader can consume.
 * Opaque payloads stay in the original ZIP. No replacement XML is built. */
export function markupCheck(
  profile: Vocabulary,
  changes: Effects,
  resolve: (prefix: string) => string | undefined,
) {
  const other = profile === strict ? transitional : strict;
  let choiceDepth = 0;
  // Namespace bindings can change at any depth. Store expanded names,
  // inheriting the same set until a child adds a local declaration.
  const scopes: (Set<string> | undefined)[] = [];
  function prefixes(text: string) {
    return (text.match(/\S+/g) ?? []).map((name) => {
      const uri = resolve(name);
      if (!uri || uri === mc) unsupported();
      return uri;
    });
  }
  return (
    tag: SaxesTagNS,
    attrs: SaxesAttributeNS[],
    n: number,
    parent: string,
  ): Action => {
    if (choiceDepth && n < choiceDepth) choiceDepth = 0;
    // The extension starts at the extLst tag itself, including its
    // attributes. Saxes still checks well-formedness of the entire subtree.
    if (tag.uri === profile.sheetNS && tag.local === "extLst") {
      if (choiceDepth || !extensionOwners.has(parent)) unsupported();
      changes.extensions++;
      return "drop";
    }
    if (tag.uri === other.sheetNS || tag.uri === other.relNS) conflict();
    let ignored = scopes[n - 1];
    let qualified = false;
    for (const a of attrs) {
      if (!a.uri) continue;
      if (a.uri === other.relNS || a.uri === other.sheetNS) conflict();
      if (a.uri === mc) {
        delete tag.attributes[a.name];
        if (a.local === "Ignorable") {
          ignored = new Set(ignored);
          for (const uri of prefixes(a.value)) ignored.add(uri);
        } else if (a.local === "MustUnderstand") {
          if (
            prefixes(a.value).some(
              (uri) => uri !== profile.sheetNS && uri !== profile.relNS,
            )
          )
            unsupported();
        } else unsupported();
      } else if (a.uri !== "http://www.w3.org/2000/xmlns/") qualified = true;
    }
    scopes[n] = ignored;
    if (choiceDepth) {
      if (n === choiceDepth && tag.uri === mc && tag.local === "Choice") {
        if (!prefixes(tag.attributes.Requires?.value ?? "").length)
          unsupported();
        return "unwrap";
      }
      if (n === choiceDepth && tag.uri === mc && tag.local === "Fallback")
        return "unwrap";
      if (
        n === choiceDepth + 1 &&
        tag.uri !== profile.sheetNS &&
        tag.local === "absPath"
      )
        return "drop";
      unsupported();
    }
    if (tag.uri === mc) {
      if (n !== 1 || parent !== "workbook" || tag.local !== "AlternateContent")
        unsupported();
      choiceDepth = n + 1;
      changes.alternatives++;
      return "unwrap";
    }
    if (tag.uri !== profile.sheetNS) {
      if (!ignored?.has(tag.uri)) unsupported();
      changes.ignoredElements++;
      return "drop";
    }
    if (qualified)
      for (const a of attrs) {
        if (!a.uri || a.uri === mc || a.uri === "http://www.w3.org/2000/xmlns/")
          continue;
        if (
          a.uri === profile.relNS &&
          ["id", "embed", "link"].includes(a.local)
        )
          continue;
        if (
          a.uri === "http://www.w3.org/XML/1998/namespace" &&
          ["space", "lang"].includes(a.local)
        )
          continue;
        if (
          a.uri === profile.relNS ||
          a.uri === profile.sheetNS ||
          !ignored?.has(a.uri)
        )
          unsupported();
        delete tag.attributes[a.name];
        changes.ignoredAttributes++;
      }
    return "keep";
  };
}

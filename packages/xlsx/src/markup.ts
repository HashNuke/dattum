import type { SaxesAttributeNS, SaxesTagNS } from "saxes";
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

/** Until full compatibility processing is available, tolerate an opaque
 * extension payload and the common non-grid absPath choice. Never discard a
 * possible second representation of actual spreadsheet data. */
export function markupCheck(
  profile: Vocabulary,
  resolve: (prefix: string) => string | undefined,
) {
  const other = profile === strict ? transitional : strict;
  let choiceDepth = 0,
    skipDepth = 0;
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
  return (tag: SaxesTagNS, attrs: SaxesAttributeNS[], parents: string[]) => {
    const n = parents.length;
    if (skipDepth) {
      if (n >= skipDepth) return;
      skipDepth = 0;
    }
    if (choiceDepth && n < choiceDepth) choiceDepth = 0;
    if (tag.uri === other.sheetNS || tag.uri === other.relNS) conflict();
    let ignored = scopes[n - 1];
    let qualified = false;
    for (const a of attrs) {
      if (!a.uri) continue;
      if (a.uri === other.relNS || a.uri === other.sheetNS) conflict();
      if (a.uri === mc) {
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
        return;
      }
      if (n === choiceDepth && tag.uri === mc && tag.local === "Fallback")
        return;
      if (
        n === choiceDepth + 1 &&
        tag.uri !== profile.sheetNS &&
        tag.local === "absPath"
      )
        return;
      unsupported();
    }
    if (tag.uri === mc) {
      if (
        n !== 1 ||
        parents[0] !== "workbook" ||
        tag.local !== "AlternateContent"
      )
        unsupported();
      choiceDepth = n + 1;
      return;
    }
    if (tag.uri !== profile.sheetNS) {
      if (!ignored?.has(tag.uri)) unsupported();
      skipDepth = n + 1;
      return;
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
      }
    if (tag.local === "ext" && parents[n - 1] === "extLst") skipDepth = n + 1;
  };
}

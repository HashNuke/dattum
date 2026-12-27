import { officeAttribute, type OfficeOmissions } from "./office-metadata.js";
import { NC_NAME_RE } from "xmlchars/xmlns/1.0/ed3.js";
import type { SaxesAttributeNS, SaxesTagNS } from "saxes";
import { extensionOwners } from "./extension-owners.js";
import { InputIssue } from "./input-issue.js";
import { strict, transitional, type Vocabulary } from "./vocabulary.js";

const mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const xml = "http://www.w3.org/XML/1998/namespace";
const xmlns = "http://www.w3.org/2000/xmlns/";
function invalid(): never {
  throw new InputIssue("corrupt", "Invalid compatibility directive");
}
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
    promoted: 0,
    extensions: 0,
    alternatives: 0,
    choices: 0,
    fallbacks: 0,
    skippedBranches: 0,
  };
}
export type Effects = ReturnType<typeof effects>;
// One active alternative lives on the physical stack. The first eligible
// Choice wins even if empty. Later wrappers still require syntax checks.
type Alternative = {
  seenChoice: boolean;
  seenFallback: boolean;
  selected: boolean;
};
export type Action = "keep" | "drop" | "unwrap" | Alternative;
export function finishAlternative(state: Alternative) {
  if (!state.seenChoice) invalid();
}

// A namespace in the map is ignorable. Its set holds scoped ProcessContent
// local names. Keep URI and name separate to avoid copying long URI strings.
type Scope = { rules: Map<string, Set<string>>; count: number };
const empty: Scope = { rules: new Map(), count: 0 };
function bound(count: number) {
  if (count > 256)
    throw new InputIssue("limit", "Compatibility declaration limit exceeded");
}
function tokens(value: string) {
  // XML whitespace is narrower than JavaScript whitespace.
  const names = value.match(/[^ \t\n\r]+/g) ?? [];
  bound(names.length);
  return names;
}

/** Project raw start tags to the events the spreadsheet reader can consume.
 * Opaque payloads stay in the original ZIP. No replacement XML is built. */
export function markupCheck(
  namespace: string,
  profile: Vocabulary | undefined,
  changes: Effects,
  office: OfficeOmissions,
  resolve: (prefix: string) => string | undefined,
) {
  const other = profile && (profile === strict ? transitional : strict);
  const scopes: Scope[] = [];
  function prefix(name: string) {
    if (!NC_NAME_RE.test(name) || name === "xmlns") invalid();
    const uri = resolve(name);
    if (!uri || uri === mc) invalid();
    return uri;
  }
  function understands(uri: string) {
    return uri === namespace || uri === profile?.relNS;
  }
  function checkDialect(uri: string) {
    if (other && (uri === other.sheetNS || uri === other.relNS)) conflict();
  }
  function declare(base: Scope, ignore: string, process: string): Scope {
    // Only copy on declaration. Resolve Ignorable first even when it follows
    // ProcessContent on the same tag. Descendants inherit names, not prefixes.
    const rules = new Map(base.rules);
    let count = base.count;
    for (const name of tokens(ignore)) {
      const uri = prefix(name);
      if (!rules.has(uri)) {
        rules.set(uri, new Set());
        bound(++count);
      }
    }
    for (const name of tokens(process)) {
      const colon = name.indexOf(":");
      if (colon < 1) invalid();
      const uri = prefix(name.slice(0, colon)),
        local = name.slice(colon + 1);
      let patterns = rules.get(uri);
      if (!patterns || (local !== "*" && !NC_NAME_RE.test(local))) invalid();
      if (patterns.has(local)) continue;
      if (patterns === base.rules.get(uri))
        rules.set(uri, (patterns = new Set(patterns)));
      patterns.add(local);
      bound(++count);
    }
    return { rules, count };
  }
  function select(
    tag: SaxesTagNS,
    attrs: SaxesAttributeNS[],
    scope: Scope,
    container: Alternative | undefined,
    unmet: boolean,
  ): Action {
    const choice = tag.local === "Choice";
    for (const a of attrs) {
      if (a.uri === mc || a.uri === xmlns) continue;
      if (
        a.uri
          ? a.uri === xml || !scope.rules.has(a.uri)
          : !choice || a.local !== "Requires"
      )
        invalid();
    }
    if (tag.local === "AlternateContent") {
      if (container) invalid();
      if (unmet) unsupported();
      changes.alternatives++;
      return { seenChoice: false, seenFallback: false, selected: false };
    }
    if (!container || container.seenFallback) invalid();
    let eligible = true;
    if (choice) {
      const names = tokens(tag.attributes.Requires?.value ?? "");
      if (!names.length) invalid();
      // Resolve the entire list even after a missing capability or a win.
      eligible = names.map(prefix).every(understands);
      container.seenChoice = true;
    } else {
      if (tag.local !== "Fallback" || !container.seenChoice) invalid();
      container.seenFallback = true;
    }
    if (container.selected || !eligible) {
      changes.skippedBranches++;
      return "drop";
    }
    // A selected branch with an unmet requirement is a mismatch. A
    // different branch cannot take its place.
    if (unmet) unsupported();
    container.selected = true;
    if (choice) changes.choices++;
    else changes.fallbacks++;
    return "unwrap";
  }
  return (
    tag: SaxesTagNS,
    attrs: SaxesAttributeNS[],
    n: number,
    parent: string,
    physical: Action | undefined,
  ): Action => {
    const container = typeof physical === "object" ? physical : undefined;
    // The extension starts at the extLst tag itself, including its
    // attributes. Saxes still checks well-formedness of the entire subtree.
    if (
      !container &&
      profile &&
      tag.uri === namespace &&
      tag.local === "extLst"
    ) {
      if (!extensionOwners.has(parent)) unsupported();
      changes.extensions++;
      return "drop";
    }
    let scope = scopes[n - 1] ?? empty;
    let qualified = false,
      ignore = "",
      process = "",
      must = "";
    for (const a of attrs) {
      if (!a.uri || a.uri === xmlns) continue;
      if (a.uri === mc) {
        delete tag.attributes[a.name];
        if (a.local === "Ignorable") ignore = a.value;
        else if (a.local === "ProcessContent") process = a.value;
        else if (a.local === "MustUnderstand") must = a.value;
        else if (a.local === "Requires") invalid();
        else unsupported();
      } else qualified = true;
    }
    if (ignore || process) scope = declare(scope, ignore, process);
    scopes[n] = scope;
    // Resolve every prefix before assessing capabilities. An ignored
    // element can contain a valid requirement that does not apply to us.
    const required = !!must && !tokens(must).map(prefix).every(understands);
    if (tag.uri === mc) return select(tag, attrs, scope, container, required);
    // Part 3 §7.5 requires an extra child to be declared ignorable. If
    // declared but understood or unwrapped, §9.4 still signals a mismatch.
    if (container && !scope.rules.has(tag.uri)) invalid();
    if (!understands(tag.uri)) {
      const patterns = scope.rules.get(tag.uri);
      if (patterns) {
        if (!patterns.has(tag.local) && !patterns.has("*")) {
          changes.ignoredElements++;
          return "drop";
        }
        if (
          attrs.some(
            (a) => a.uri === xml && ["base", "lang", "space"].includes(a.local),
          )
        )
          invalid();
        if (container || required) unsupported();
        changes.promoted++;
        return "unwrap";
      }
    }
    // An extra child of AlternateContent is legal only when dropped.
    // Apply the Part 3 overview conservatively to ordinary elements too.
    if (container || required) unsupported();
    checkDialect(tag.uri);
    // XML attribute order is immaterial. Inspect every surviving name for
    // dialect conflicts before reporting an otherwise unsupported feature.
    let unknown = tag.uri !== namespace;
    if (qualified)
      for (const a of attrs) {
        if (!a.uri || a.uri === mc || a.uri === xmlns) continue;
        if (
          a.uri === profile?.relNS &&
          ["id", "embed", "link"].includes(a.local)
        )
          continue;
        if (a.uri === xml && ["space", "lang"].includes(a.local)) continue;
        if (a.uri === xml || understands(a.uri) || !scope.rules.has(a.uri)) {
          checkDialect(a.uri);
          unknown = true;
        } else {
          delete tag.attributes[a.name];
          changes.ignoredAttributes++;
          if (profile && officeAttribute(parent, tag.local, a))
            office.attributes++;
        }
      }
    if (unknown) unsupported();
    return "keep";
  };
}

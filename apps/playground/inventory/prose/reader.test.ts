import { createHash } from "node:crypto";
import { readFileSync } from "node:fs";
import { expect, it } from "vitest";
import catalog from "./review.json";
import { examples, identity } from "./reader";
import { scan } from "../../../../packages/xlsx/src/xml.js";
import {
  strict,
  transitional,
} from "../../../../packages/xlsx/src/vocabulary.js";

it("requires the exact reviewed source and clause locations", () => {
  for (const [file, digest] of [
    ["review.json", identity.reviewSha256],
    ["part-three.json", identity.locationsSha256],
  ]) {
    const bytes = readFileSync(new URL(file, import.meta.url));
    expect(createHash("sha256").update(bytes).digest("hex"), file).toBe(digest);
  }
  expect(catalog.pdfSha256).toBe(identity.pdfSha256);
  expect(catalog.textSha256).toBe(identity.textSha256);
});

type Result =
  | { output: string }
  | { error: "corrupt" | "unsupported"; beforeChildren?: true };
type Example = [source: string, result: Result];
type Pair = [
  key: string,
  difference: string,
  control: Example,
  variation: Example,
];
const output = (value: string): Result => ({ output: value });
const invalid: Result = { error: "corrupt" },
  mismatch: Result = { error: "unsupported" };
const mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const hint = 'x:hint="7"';
const ignore = 'm:Ignorable="x"';
const requireX = 'm:MustUnderstand="x"';
const requireS = 'm:MustUnderstand="s"';
const selectX = 'm:ProcessContent="x:box"';
const promote = ignore + " " + selectX;
const row = '<row r="1"/>',
  other = '<row r="2"/>';
function choice(prefix = "s", body = row, attrs = "") {
  return (
    '<m:Choice Requires="' + prefix + '" ' + attrs + ">" + body + "</m:Choice>"
  );
}
function fallback(body = other, attrs = "") {
  return "<m:Fallback " + attrs + ">" + body + "</m:Fallback>";
}
function alternative(body: string, attrs = "") {
  return "<m:AlternateContent " + attrs + ">" + body + "</m:AlternateContent>";
}
// Explicit control projections are independent of scan(). Curly braces
// below stand for worksheet-level declarations supplied by each dialect.
const root = (body = "", attrs = "") =>
  "<worksheet {ns} " + attrs + ">" + body + "</worksheet>";
const sheet = (
  body = "",
  attrs = "",
  expected: Result = output(""),
): Example => [root(body, attrs), expected];
const visible = output('<row r="1"></row>');
const second = output('<row r="2"></row>');
const valid = choice();
const first = alternative(valid);
const optional = "<x:box>" + row + "</x:box>";
const ext = "<extLst>" + alternative(valid, requireX) + "</extLst>";
const extra = "<x:box/>";
const opaque = sheet(ext);
const wrongExtension = sheet("<x:extLst/>", "", mismatch);
const emptySheet = "<worksheet/>";
const outer = (body: string): string => alternative(choice("s", body), "{ns}");
const atRoot = (attrs: string): Example => sheet("", attrs);
const aliases = 'xmlns:i="urn:optional"';
const pairs: Pair[] = [
  [
    "MCE-001",
    "rebind the directive prefix to a lookalike URI",
    atRoot(ignore),
    sheet("", 'xmlns:f="' + mc + '/typo" f:Ignorable="x"', mismatch),
  ],
  [
    "MCE-003",
    "remove the local declaration for the prefix",
    atRoot(aliases + ' m:Ignorable="i"'),
    sheet("", 'm:Ignorable="i"', invalid),
  ],
  [
    "MCE-004",
    "rebind a prefix required by a choice",
    sheet(alternative(valid + fallback()), "", visible),
    sheet(
      alternative(choice("s", row, 'xmlns:s="urn:optional"') + fallback()),
      "",
      second,
    ),
  ],
  [
    "MCE-005",
    "move a nested demand out of the opaque list",
    opaque,
    sheet(alternative(valid, requireX), "", mismatch),
  ],
  [
    "MCE-006",
    "change only the expanded name of the extension",
    sheet("<s:extLst/>"),
    wrongExtension,
  ],
  [
    "MCE-007",
    "apply the same vocabulary outside an extension",
    sheet(first, "", visible),
    sheet("<extLst>" + first + "</extLst>"),
  ],
  [
    "MCE-008",
    "remove the wrapper from the promotion list",
    sheet(optional, promote, visible),
    sheet(optional, ignore),
  ],
  [
    "MCE-009",
    "remove the declaration for an unsupported required name",
    sheet("", requireX, mismatch),
    sheet("", 'm:MustUnderstand="missing"', invalid),
  ],
  [
    "MCE-010",
    "replace a consumed relationship property with an unhandled one",
    sheet('<drawing r:id="a"/>', "", output('<drawing r:id="a"></drawing>')),
    sheet('<drawing r:fancy="a"/>', "", mismatch),
  ],
  [
    "MCE-012",
    "change the URI of a second compatibility prefix",
    atRoot('xmlns:n="' + mc + '" n:Ignorable="x"'),
    sheet("", 'xmlns:n="' + mc + '2" n:Ignorable="x"', mismatch),
  ],
  [
    "MCE-013",
    "remove the namespace from a choice directive",
    sheet(alternative(choice("s", row, ignore)), "", visible),
    sheet(alternative(choice("s", row, 'Ignorable="x"')), "", invalid),
  ],
  [
    "MCE-014",
    "add a reserved XML property to a choice",
    sheet(first, "", visible),
    sheet(alternative(choice("s", row, 'xml:lang="fr"')), "", invalid),
  ],
  [
    "MCE-015",
    "replace XML whitespace with a comma",
    atRoot('m:Ignorable=" x&#9;x "'),
    sheet("", 'm:Ignorable="x,x"', invalid),
  ],
  [
    "MCE-016",
    "ignore an alias for the directive namespace",
    atRoot(ignore),
    sheet("", 'xmlns:n="' + mc + '" m:Ignorable="n"', invalid),
  ],
  [
    "MCE-017",
    "remove the prefix from one pattern",
    atRoot(ignore + ' m:ProcessContent=" x:box  x:* "'),
    sheet("", ignore + ' m:ProcessContent=" box  x:* "', invalid),
  ],
  [
    "MCE-018",
    "rebind an inherited ignorable alias",
    sheet(
      '<row m:ProcessContent="i:box"/>',
      ignore + " " + aliases,
      output("<row></row>"),
    ),
    sheet(
      '<row xmlns:i="urn:other" m:ProcessContent="i:box"/>',
      ignore + " " + aliases,
      invalid,
    ),
  ],
  [
    "MCE-019",
    "change a wildcard to an exact lowercase name",
    sheet(
      optional + "<x:Box>" + other + "</x:Box>",
      ignore + ' m:ProcessContent="x:*"',
      output('<row r="1"></row><row r="2"></row>'),
    ),
    sheet(optional + "<x:Box>" + other + "</x:Box>", promote, visible),
  ],
  [
    "MCE-020",
    "require an unresolved second namespace",
    atRoot('m:MustUnderstand=" s&#x9;r "'),
    sheet("", 'm:MustUnderstand=" s&#x9;missing "', invalid),
  ],
  [
    "MCE-021",
    "require a second alias of the compatibility namespace",
    atRoot(requireS),
    sheet("", 'xmlns:n="' + mc + '" m:MustUnderstand="n"', invalid),
  ],
  [
    "MCE-022",
    "remove the qualification from an extra attribute",
    sheet(alternative(valid, ignore + " " + hint), "", visible),
    sheet(alternative(valid, ignore + ' hint="7"'), "", invalid),
  ],
  [
    "MCE-023",
    "repeat the trailing fallback",
    sheet(alternative(valid + choice("x") + fallback()), "", visible),
    sheet(
      alternative(valid + choice("x") + fallback() + fallback()),
      "",
      invalid,
    ),
  ],
  [
    "MCE-024",
    "remove the declaration covering extra children",
    sheet(
      alternative(extra + valid + extra + fallback() + extra, ignore),
      "",
      visible,
    ),
    sheet(alternative(extra + valid + extra + fallback() + extra), "", invalid),
  ],
  [
    "MCE-025",
    "detach Choice from its alternative",
    sheet(first, "", visible),
    sheet(valid, "", invalid),
  ],
  [
    "MCE-026",
    "replace a nonempty Requires list with whitespace",
    sheet(alternative(choice(" s&#9;r ")), "", visible),
    sheet(alternative(choice(" &#9; ")), "", invalid),
  ],
  [
    "MCE-026",
    "interpret the §7.6 note about the directive namespace",
    sheet(first, "", visible),
    sheet(alternative(choice("m")), "", invalid),
  ],
  [
    "MCE-027",
    "remove inherited permission for a Choice attribute",
    sheet(alternative(choice("s", row, hint)), ignore, visible),
    sheet(alternative(choice("s", row, hint)), "", invalid),
  ],
  [
    "MCE-028",
    "detach Fallback from its alternative",
    sheet(alternative(choice("x") + fallback()), "", second),
    sheet(fallback(), "", invalid),
  ],
  [
    "MCE-029",
    "add an unqualified Requires to Fallback",
    sheet(
      alternative(choice("x") + fallback(other, ignore + " " + hint)),
      "",
      second,
    ),
    sheet(
      alternative(
        choice("x") + fallback(other, ignore + " " + hint + ' Requires="s"'),
      ),
      "",
      invalid,
    ),
  ],
  [
    "MCE-030",
    "move extLst to an unapproved parent",
    opaque,
    sheet("<sheetData>" + ext + "</sheetData>", "", mismatch),
  ],
  [
    "MCE-032",
    "switch only the required vocabulary",
    sheet(alternative(valid + fallback()), "", visible),
    sheet(alternative(choice("x") + fallback()), "", second),
  ],
  [
    "MCE-033",
    "demand a missing capability on the active alternative",
    sheet(alternative(valid, requireS), "", visible),
    sheet(alternative(valid, requireX), "", mismatch),
  ],
  [
    "MCE-034",
    "activate a dropped wrapper containing a choice",
    sheet("<x:box " + requireX + ">" + first + "</x:box>", ignore),
    sheet("<x:box " + requireX + ">" + first + "</x:box>", promote, mismatch),
  ],
  [
    "MCE-035",
    "keep a selected branch despite its additional unmet demand",
    sheet(alternative(choice("s", row, requireS) + fallback()), "", visible),
    sheet(alternative(choice("s", row, requireX) + fallback()), "", mismatch),
  ],
  [
    "MCE-036",
    "make an otherwise identical projection require a missing capability",
    sheet(first, "", visible),
    sheet(alternative(valid, requireX), "", mismatch),
  ],
  [
    "MCE-037",
    "omit the mandatory Requires list",
    sheet(first, "", visible),
    sheet(alternative("<m:Choice>" + row + "</m:Choice>"), "", invalid),
  ],
  [
    "MCE-038",
    "use the same local name in the sheet vocabulary",
    sheet('<x:row r="1"/>', ignore),
    sheet(row, ignore, visible),
  ],
  [
    "MCE-039",
    "qualify just one ordinary property",
    sheet('<row r="1" x:hint="7"/>', ignore, visible),
    sheet('<row x:r="1" x:hint="7"/>', ignore, output("<row></row>")),
  ],
  [
    "MCE-040",
    "move self-declared promotion under an extension",
    sheet("<x:box " + promote + ">" + row + "</x:box>", "", visible),
    sheet("<extLst><x:box " + promote + ">" + row + "</x:box></extLst>"),
  ],
  [
    "MCE-041",
    "give a promoted wrapper inherited XML state",
    sheet("<x:box " + hint + "/>", promote),
    sheet("<x:box " + hint + ' xml:base="/"/>', promote, invalid),
  ],
  [
    "MCE-042",
    "supply the second capability needed by the first of three choices",
    sheet(
      alternative(choice("s x", other) + valid + choice("s", other)),
      "",
      visible,
    ),
    sheet(
      alternative(choice("s r", other) + valid + choice("s", other)),
      "",
      second,
    ),
  ],
  [
    "MCE-043",
    "make the empty choice eligible before the fallback",
    sheet(alternative(choice("x") + choice("x", "") + fallback()), "", second),
    sheet(alternative(choice("x") + choice("s", "") + fallback())),
  ],
  [
    "MCE-044",
    "add a second effective root",
    [outer(emptySheet), output("")],
    [outer(emptySheet + emptySheet), invalid],
  ],
  [
    "MCE-044",
    "remove the only effective root",
    [outer(emptySheet), output("")],
    [outer(""), invalid],
  ],
  [
    "MCE-045",
    "make the parent of an unmet requirement visible",
    sheet("<x:box><row " + requireX + "/></x:box>", ignore),
    sheet("<x:box><row " + requireX + "/></x:box>", promote, mismatch),
  ],
  [
    "MCE-046",
    "change the requirement of a promoted wrapper",
    sheet("<x:box " + requireS + ">" + row + "</x:box>", promote, visible),
    sheet("<x:box " + requireX + ">" + row + "</x:box>", promote, {
      error: "unsupported",
      beforeChildren: true,
    }),
  ],
  [
    "MCE-047",
    "drop a promoted run around a nested branch",
    sheet(
      "<is><t>A<x:box " +
        hint +
        ">B" +
        alternative(choice("s", "C")) +
        "D</x:box>E</t></is>",
      promote,
      output("<is><t>ABCDE</t></is>"),
    ),
    sheet(
      "<is><t>A<x:box " +
        hint +
        ">B" +
        alternative(choice("s", "C")) +
        "D</x:box>E</t></is>",
      ignore,
      output("<is><t>AE</t></is>"),
    ),
  ],
  [
    "MCE-048",
    "promote an ignorable extra child",
    sheet(alternative(extra + valid, ignore), "", visible),
    sheet(alternative(extra + valid, promote), "", mismatch),
  ],
  [
    "MCE-048",
    "make an extra child understood",
    sheet(alternative(extra + valid, 'm:Ignorable="x s"'), "", visible),
    sheet(alternative("<s:box/>" + valid, 'm:Ignorable="x s"'), "", mismatch),
  ],
  [
    "MCE-049",
    "withdraw the only eligible choice",
    sheet(first, "", visible),
    sheet(alternative(choice("x"))),
  ],
  [
    "MCE-050",
    "activate an unmet branch requirement",
    sheet(alternative(choice("x", row, requireX) + fallback()), "", second),
    sheet(alternative(choice("s", row, requireX) + fallback()), "", mismatch),
  ],
  [
    "MCE-050",
    "require a capability even without a selected branch",
    sheet(alternative(choice("x"), requireS)),
    sheet(alternative(choice("x"), requireX), "", mismatch),
  ],
  [
    "MCE-051",
    "choose which nested alternative to visit",
    sheet(
      alternative(
        choice("s", first) + fallback(alternative(choice("s", other))),
      ),
      "",
      visible,
    ),
    sheet(
      alternative(
        choice("x", first) + fallback(alternative(choice("s", other))),
      ),
      "",
      second,
    ),
  ],
  [
    "MCE-052",
    "place a demand directly on the extension boundary",
    sheet("<extLst " + requireX + ">" + first + "</extLst>"),
    sheet(
      "<sheetData " + requireX + ">" + first + "</sheetData>",
      "",
      mismatch,
    ),
  ],
  [
    "MCE-053",
    "remove only the qualified attribute and directive",
    sheet('<row r="1" ' + hint + " " + ignore + "/>", "", visible),
    sheet('<row r="1" ' + hint + "/>", "", mismatch),
  ],
  [
    "MCE-054",
    "resolve a nested promotion inside a retained sheetData",
    sheet(
      "<sheetData><x:box>" + first + "</x:box></sheetData>",
      promote,
      output('<sheetData><row r="1"></row></sheetData>'),
    ),
    sheet(
      "<sheetData><x:box>" + first + "</x:box></sheetData>",
      ignore,
      output("<sheetData></sheetData>"),
    ),
  ],
  [
    "MCE-055",
    "require an unavailable capability on an ordinary worksheet",
    atRoot(requireS),
    sheet("", requireX, mismatch),
  ],
];

it("accounts for every review key and requires concrete pairs for all linked examples", () => {
  const keys = catalog.rules.map((r) => r.key);
  expect(new Set(keys).size).toBe(55);
  expect(Object.keys(examples).sort()).toEqual([...keys].sort());
  const linked = Object.entries(examples)
    .filter(([, e]) => e.status !== "review" && e.status !== "deferred")
    .map(([key]) => key);
  expect([...new Set(pairs.map(([key]) => key))].sort()).toEqual(linked.sort());
  for (const [key, difference, control, variation] of pairs) {
    expect(control[0], key + " " + difference).not.toBe(variation[0]);
    expect(control[1], key + " " + difference).not.toEqual(variation[1]);
  }
});

for (const { sheetNS, relNS, dialect } of [strict, transitional]) {
  // This trace records expanded names and values at the consumer boundary.
  // It is deliberately not a serializer or a worksheet schema validator.
  const bindings =
    'xmlns="' +
    sheetNS +
    '" xmlns:s="' +
    sheetNS +
    '" xmlns:r="' +
    relNS +
    '" xmlns:m="' +
    mc +
    '" xmlns:x="urn:optional"';
  function project(source: string, events: string[]) {
    const xml = source.replace("{ns}", bindings);
    const stack: string[] = [];
    let roots = 0;
    scan(
      new Map([["case", new TextEncoder().encode(xml)]]),
      "case",
      sheetNS,
      "worksheet",
      (path, tag) => {
        expect(tag.uri).toBe(sheetNS);
        if (!stack.length) {
          expect(tag.local).toBe("worksheet");
          roots++;
        }
        stack.push(tag.local);
        expect(path).toBe(stack.join("/"));
        const attrs = Object.values(tag.attributes)
          .filter((a) => a.uri !== "http://www.w3.org/2000/xmlns/")
          .map((a) => {
            expect(["", relNS]).toContain(a.uri);
            return (a.uri ? "r:" : "") + a.local + '="' + a.value + '"';
          });
        if (path === "worksheet") expect(attrs).toEqual([]);
        else events.push("<" + [tag.local, ...attrs].join(" ") + ">");
      },
      (path, text) => {
        expect(path).toBe(stack.join("/"));
        const name = stack.pop();
        if (text) events.push(text);
        if (stack.length) events.push("</" + name + ">");
      },
    );
    expect(roots).toBe(1);
    expect(stack).toEqual([]);
    return events.join("");
  }
  for (const [key, difference, control, variation] of pairs) {
    it(key + " · " + dialect + " · " + difference, () => {
      for (const [source, expected] of [control, variation]) {
        const events: string[] = [];
        if ("error" in expected) {
          expect(() => project(source, events), source).toThrow(
            expect.objectContaining({ code: expected.error }),
          );
          // A late refusal cannot retract data already sent to a consumer.
          if (expected.beforeChildren) expect(events).toEqual([]);
        } else expect(project(source, events), source).toEqual(expected.output);
      }
    });
  }
}

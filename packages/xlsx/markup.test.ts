import { expect, it } from "vitest";
import { scan } from "./src/xml.js";
import { strict, transitional } from "./src/vocabulary.js";

const mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const extra = 'xmlns:mc="' + mc + '" xmlns:q="urn:optional"';
const ignore = ' mc:Ignorable="q" ';
const limit = 32767 * 7;

function capture(xml: string, ns: string, root = "worksheet") {
  const events: unknown[] = [];
  scan(
    new Map([["part", new TextEncoder().encode(xml)]]),
    "part",
    ns,
    root,
    (path, tag) =>
      events.push([
        path,
        Object.values(tag.attributes)
          .filter((a) => a.uri !== "http://www.w3.org/2000/xmlns/")
          .map((a) => [a.uri, a.local, a.value]),
      ]),
    (path, value) => events.push([path, value]),
  );
  return events;
}

for (const { sheetNS: ns, dialect } of [strict, transitional]) {
  const sheet = (body: string, attrs = "") =>
    '<worksheet xmlns="' +
    ns +
    '" ' +
    extra +
    attrs +
    ">" +
    body +
    "</worksheet>";
  const row = (cells: string) =>
    '<sheetData><row r="1">' + cells + "</row></sheetData>";
  it(
    "emits only effective " + dialect + " paths, attributes and text in order",
    () => {
      const child = '<q:row><q:t>ignored</q:t><c r="A9"/></q:row>';
      const long = "x".repeat(68000);
      const input = sheet(
        row(
          '<c r="A1" q:hint="secret"><is><t xml:space="preserve"> a' +
            child +
            "<![CDATA[b]]>" +
            long +
            "c </t></is></c>" +
            child +
            '<c r="B1"><f>B' +
            child +
            "2</f><v>4" +
            child +
            "2</v></c>",
        ),
        ignore,
      );
      const flat = sheet(
        row(
          '<c r="A1"><is><t xml:space="preserve"> ab' +
            long +
            "c </t></is></c>" +
            '<c r="B1"><f>B2</f><v>42</v></c>',
        ),
      );
      expect(capture(input, ns)).toEqual(capture(flat, ns));
    },
  );

  it(
    "honors the " +
      dialect +
      " extension boundary including its own attributes",
    () => {
      const ext =
        '<extLst mc:MustUnderstand="q" q:attr="ignored"><ext uri="test"><v><v/></v><q:row><t>ignored</t></q:row></ext></extLst>';
      expect(capture(sheet(row("<c>" + ext + "</c>") + ext), ns)).toEqual(
        capture(sheet(row("<c/>")), ns),
      );
    },
  );

  it("refuses an extLst in the wrong " + dialect + " position", () => {
    for (const input of [
      "<sheetData><extLst/></sheetData>",
      "<c><extLst/></c>",
      "<sheetViews><row><extLst/></row></sheetViews>",
    ])
      expect(() => capture(sheet(input), ns)).toThrow(
        expect.objectContaining({ code: "unsupported" }),
      );
  });

  it("still rejects a visible nested " + dialect + " cell value", () => {
    expect(() =>
      capture(sheet(row("<c><v>1<q:skip/><v>2</v></v></c>"), ignore), ns),
    ).toThrow(expect.objectContaining({ code: "corrupt" }));
  });

  it(
    "charges raw " + dialect + " input even when not delivered to cell readers",
    () => {
      for (const body of [
        "x".repeat(limit + 1),
        '<a key="' + "x".repeat(32768) + '"/>',
        "<" + "x".repeat(257) + "/>",
        "<a>".repeat(47) + "</a>".repeat(47),
      ]) {
        for (const name of ["q:skip", "extLst"]) {
          expect(() =>
            capture(
              sheet("<" + name + ">" + body + "</" + name + ">", ignore),
              ns,
            ),
          ).toThrow(expect.objectContaining({ code: "limit" }));
        }
      }
      expect(() => capture(sheet("<extLst><x></extLst>"), ns)).toThrow(
        expect.objectContaining({ code: "corrupt" }),
      );
    },
  );

  it("bounds " + dialect + " effective text across removed subtrees", () => {
    const wrap = (t: string) => sheet(row("<c><v>" + t + "</v></c>"), ignore);
    const text = "a".repeat(limit - 1) + "<q:x/>b";
    expect(capture(wrap(text), ns)).toEqual(
      capture(wrap("a".repeat(limit - 1) + "b"), ns),
    );
    expect(() => capture(wrap(text + "c"), ns)).toThrow(
      expect.objectContaining({ code: "limit" }),
    );
  });

  it(
    "promotes a wrapper by namespace and local name, independent of order in " +
      dialect,
    () => {
      const cells = '<c r="A1"><v>4<x:keep>2</x:keep></v></c>';
      const nested =
        '<x:keep drop="yes" x:hint="secret">' + cells + "</x:keep>";
      for (const attrs of [
        'mc:ProcessContent="q:keep" mc:Ignorable="x"',
        'mc:Ignorable="q" mc:ProcessContent=" x:keep&#x9; q:second "',
      ]) {
        const wrapped = sheet(
          row('<q:Keep><c r="B5"/></q:Keep>' + nested),
          ' xmlns:x="urn:optional" ' + attrs,
        );
        expect(capture(wrapped, ns)).toEqual(
          capture(sheet(row('<c r="A1"><v>42</v></c>')), ns),
        );
      }
    },
  );

  it(
    "isolates nested patterns, restores siblings and keeps URI bindings for " +
      dialect,
    () => {
      const input = sheet(
        "<sheetData>" +
          '<row mc:ProcessContent="q:keep"><q:keep><c/></q:keep><q:wrap><c/></q:wrap></row>' +
          "<row><q:keep><c/></q:keep></row>" +
          '<row mc:ProcessContent="q:*"><q:wrap><c/></q:wrap>' +
          '<q:wrap xmlns:q="urn:different" mc:Ignorable="q"><c/></q:wrap>' +
          '<x:child xmlns:x="urn:optional"><c/></x:child></row>' +
          "</sheetData>",
        ignore,
      );
      expect(capture(input, ns)).toEqual(
        capture(
          sheet(
            "<sheetData><row><c/></row><row/><row><c/><c/></row></sheetData>",
          ),
          ns,
        ),
      );
    },
  );

  it(
    "uses the active " + dialect + " vocabulary even when declared ignorable",
    () => {
      const input = sheet(
        '<row xmlns:z="' +
          ns +
          '" mc:ProcessContent="z:*" mc:Ignorable="z"><z:c/></row>',
      );
      expect(capture(input, ns)).toEqual(capture(sheet("<row><c/></row>"), ns));
    },
  );

  it(
    "checks active and promoted requirements but skips ignored " +
      dialect +
      " nodes",
    () => {
      const inactive =
        '<q:wrap mc:MustUnderstand="q"><c mc:Ignorable="bad"/></q:wrap>';
      expect(capture(sheet(inactive, ignore), ns)).toEqual(
        capture(sheet(""), ns),
      );
      const mismatch = expect.objectContaining({ code: "unsupported" });
      expect(() =>
        capture(sheet(inactive, ignore + 'mc:ProcessContent="q:*"'), ns),
      ).toThrow(mismatch);
      expect(() =>
        capture(sheet('<row mc:MustUnderstand="q"/>', ignore), ns),
      ).toThrow(mismatch);
    },
  );

  it(
    "retains a single effective " +
      dialect +
      " root and rejects missing or multiple roots",
    () => {
      const wrap = (value: string) =>
        "<q:wrap " +
        extra +
        ignore +
        'mc:ProcessContent="q:*">' +
        value +
        "</q:wrap>";
      expect(capture(wrap(sheet("<sheetData/>")), ns)).toEqual(
        capture(sheet("<sheetData/>"), ns),
      );
      for (const body of [
        "",
        sheet("") + sheet(""),
        "stray" + sheet(""),
        sheet("") + "stray",
      ])
        expect(() => capture(wrap(body), ns)).toThrow(
          expect.objectContaining({ code: "corrupt" }),
        );
      expect(() => capture("<q:wrap " + extra + ignore + "/>", ns)).toThrow(
        expect.objectContaining({ code: "corrupt" }),
      );
    },
  );

  it(
    "does not apply XML wrapper properties to promoted " + dialect + " text",
    () => {
      for (const attr of [
        'xml:base="local/"',
        'xml:lang="fr"',
        'xml:space="preserve"',
      ]) {
        expect(() =>
          capture(
            sheet("<q:wrap " + attr + "/>", ignore + 'mc:ProcessContent="q:*"'),
            ns,
          ),
        ).toThrow(expect.objectContaining({ code: "corrupt" }));
      }
    },
  );

  it(
    "separates dormant " +
      dialect +
      " namespace declarations from active dialect conflicts",
    () => {
      const opposite = ns === strict.sheetNS ? transitional : strict;
      const attrs =
        ' xmlns:z="' + opposite.sheetNS + '" xmlns:o="' + opposite.relNS + '" ';
      const mixed = sheet(
        '<z:row><c/></z:row><row o:id="x"/>',
        attrs + 'mc:Ignorable="z o"',
      );
      expect(capture(mixed, ns)).toEqual(capture(sheet("<row/>"), ns));
      expect(() => capture(sheet('<row o:id="x"/>', attrs), ns)).toThrow(
        expect.objectContaining({ code: "conflict" }),
      );
      expect(() =>
        capture(sheet('<row mc:MustUnderstand="z"/>', attrs), ns),
      ).toThrow(expect.objectContaining({ code: "unsupported" }));
    },
  );
}

it.each([
  'mc:Ignorable="missing"',
  'mc:Ignorable="mc"',
  'mc:MustUnderstand="mc"',
  'mc:Ignorable="q&#xA0;q"',
  'mc:MustUnderstand="q missing"',
  'mc:ProcessContent="q:wrap"',
  'mc:Ignorable="q" mc:ProcessContent="missing:wrap"',
  ...[
    "plain",
    "q:",
    ":item",
    "q:a:b",
    "q:1",
    "q:*x",
    "q:?",
    "mc:*",
    "q:*&#xA0;q:n",
  ].map((s) => 'mc:Ignorable="q" mc:ProcessContent="' + s + '"'),
])("identifies invalid compatibility syntax in %s", (attrs) => {
  const xml =
    '<worksheet xmlns="' + strict.sheetNS + '" ' + extra + " " + attrs + "/>";
  expect(() => capture(xml, strict.sheetNS)).toThrow(
    expect.objectContaining({ code: "corrupt" }),
  );
});

it("accepts empty lists, legal non-ASCII names and XML whitespace", () => {
  const header = '<worksheet xmlns="' + strict.sheetNS + '" ' + extra;
  const flat = capture(header + "><row/></worksheet>", strict.sheetNS);
  expect(
    capture(
      header +
        ' mc:Ignorable="&#xD;" mc:ProcessContent="" mc:MustUnderstand="&#10;&#9;"><row/></worksheet>',
      strict.sheetNS,
    ),
  ).toEqual(flat);
  const wrapped =
    header +
    ' xmlns:ø="urn:optional" mc:ProcessContent="&#13;ø:行&#xA; " mc:Ignorable="q"><q:行><row/></q:行></worksheet>';
  expect(capture(wrapped, strict.sheetNS)).toEqual(flat);
});

it.each(["PreserveElements", "PreserveAttributes"])(
  "refuses historical %s without claiming preservation",
  (name) => {
    const xml =
      '<worksheet xmlns="' +
      strict.sheetNS +
      '" ' +
      extra +
      ignore +
      "mc:" +
      name +
      '="q:*"/>';
    expect(() => capture(xml, strict.sheetNS)).toThrow(
      expect.objectContaining({ code: "unsupported" }),
    );
  },
);

it("bounds both individual directives and distinct inherited rules", () => {
  const header = '<worksheet xmlns="' + strict.sheetNS + '" ' + extra + ignore;
  const patterns = (prefix: string, n: number) =>
    'mc:ProcessContent="' +
    Array.from({ length: n }, (_, i) => "q:" + prefix + i).join(" ") +
    '"';
  for (const sample of [
    header + patterns("a", 257) + "/>",
    header +
      patterns("a", 140) +
      "><row " +
      patterns("b", 140) +
      "/></worksheet>",
  ])
    expect(() => capture(sample, strict.sheetNS)).toThrow(
      expect.objectContaining({ code: "limit" }),
    );
});

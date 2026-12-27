import { expect, it } from "vitest";
import { scan } from "./src/xml.js";
import { strict, transitional } from "./src/vocabulary.js";

const mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
function choice(requires: string, content: string, attrs = "") {
  return (
    '<m:Choice Requires="' +
    requires +
    '" ' +
    attrs +
    ">" +
    content +
    "</m:Choice>"
  );
}
function fallback(content: string, attrs = "") {
  return "<m:Fallback " + attrs + ">" + content + "</m:Fallback>";
}
function branch(content: string, attrs = "") {
  return (
    "<m:AlternateContent " + attrs + ">" + content + "</m:AlternateContent>"
  );
}

for (const profile of [strict, transitional]) {
  const other = profile === strict ? transitional : strict;
  const { dialect, sheetNS: ns, relNS } = profile;
  const shared =
    'xmlns:m="' +
    mc +
    '" xmlns:x="urn:extra" xmlns:u="' +
    ns +
    '" xmlns:r="' +
    relNS +
    '" xmlns:alt="' +
    other.sheetNS +
    '"';
  const sheet = (body: string) =>
    '<worksheet xmlns="' + ns + '" ' + shared + ">" + body + "</worksheet>";
  function read(xml: string) {
    const events: string[] = [];
    scan(
      new Map([["sheet", new TextEncoder().encode(xml)]]),
      "sheet",
      ns,
      "worksheet",
      (p, tag) => events.push(p + " " + (tag.attributes.r?.value ?? "")),
      (p, t) => events.push("/" + p + " " + t),
    );
    return events;
  }

  const a = '<row r="1"/>',
    b = '<row r="2"/>',
    c = '<row r="3"/>';
  const cases = [
    [
      "first eligible",
      choice("x", a) + choice("u", b) + choice("r", c) + fallback(a),
      b,
    ],
    [
      "all capabilities",
      choice("x u", a) + choice(" r&#9;u ", b) + fallback(c),
      b,
    ],
    [
      "empty eligible choice",
      choice("u", "") + choice("u", a) + fallback(b),
      "",
    ],
    ["fallback", choice("alt", a) + choice("r x", b) + fallback(c), c],
    ["empty fallback", choice("x", a) + fallback(""), ""],
    ["no eligible choice", choice("x", a), ""],
    [
      "inactive requirement",
      choice("x", a, 'm:MustUnderstand="x"') + fallback(b),
      b,
    ],
    [
      "later requirement",
      choice("u", a) +
        choice("u", c, 'm:MustUnderstand="x"') +
        fallback(b, 'm:MustUnderstand="x"'),
      a,
    ],
    [
      "local binding",
      choice("x", a, 'xmlns:x="' + ns + '"') + choice("x", b) + fallback(c),
      a,
    ],
    [
      "nested",
      choice("x", a) + fallback(branch(choice("alt", b) + fallback(c))),
      c,
    ],
    [
      "discarded application markup",
      choice("x", '<alt:row><c m:MustUnderstand="unbound"/></alt:row>') +
        fallback(a),
      a,
    ],
    [
      "ignored siblings",
      "<x:skip/>" + choice("u", b) + "<x:skip/>" + fallback(c) + "<x:skip/>",
      b,
    ],
  ];
  it.each(cases)(
    "flattens the " + dialect + " %s case to ordinary events",
    (_, source, flat) => {
      const body = branch(source, 'm:Ignorable="x" x:hint="secret"');
      expect(read(sheet("<sheetData>" + body + "</sheetData>"))).toEqual(
        read(sheet("<sheetData>" + flat + "</sheetData>")),
      );
    },
  );

  it(
    "promotes exactly the selected " +
      dialect +
      " text even around CDATA and chunk boundaries",
    () => {
      const long = "z".repeat(68000);
      const inner = branch(
        " \n " +
          choice("x", "inactive") +
          "\t" +
          fallback(long + "<![CDATA[kept]]>") +
          "\n",
      );
      const wrap = (value: string) =>
        sheet(
          "<sheetData><row><c><v>0" + value + "1</v></c></row></sheetData>",
        );
      expect(read(wrap(inner))).toEqual(read(wrap(long + "kept")));
      expect(read(wrap(branch(choice("x", long))))).toEqual(read(wrap("")));
    },
  );

  it(
    "applies branch attributes in scope without leaking them to the next " +
      dialect +
      " sibling",
    () => {
      const content = choice(
        "u",
        "<x:wrap>" + a + "</x:wrap>",
        'x:attr="v" m:ProcessContent="x:wrap"',
      );
      const active = branch(content, 'm:Ignorable="x"');
      expect(read(sheet(active + b))).toEqual(read(sheet(a + b)));
      expect(() => read(sheet(active + "<x:wrap/>"))).toThrow(
        expect.objectContaining({ code: "unsupported" }),
      );
    },
  );

  it(
    "requires one effective root on a " + dialect + " root alternative",
    () => {
      const flat = sheet("<sheetData/>");
      const outer = (value: string) => branch(choice("u", value), shared);
      expect(read(outer(flat))).toEqual(read(flat));
      for (const value of ["", flat + flat, '<other xmlns="' + ns + '"/>'])
        expect(() => read(outer(value))).toThrow(
          expect.objectContaining({ code: "corrupt" }),
        );
      expect(() => read(branch(choice("x", flat), shared))).toThrow(
        expect.objectContaining({ code: "corrupt" }),
      );
    },
  );
  const chosen = choice("u", a);
  it.each([
    choice("x", a),
    fallback(b),
    branch(""),
    branch(fallback(a)),
    branch(chosen + "<unexpected/>"),
    branch(chosen + "<x:extra/>"),
    branch(chosen + "<u:extLst/>"),
    branch(chosen + fallback(a) + fallback(b)),
    branch(chosen + fallback(a) + choice("x", b)),
    branch(chosen + "<m:Choice/>"),
    branch(chosen + choice("x missing", b)),
    branch(chosen + branch(choice("x", a))),
    branch(choice("u", b, 'other="bad"')),
    branch(chosen, 'Requires="u"'),
    branch(chosen, 'xml:space="preserve"'),
    branch(chosen + fallback(b, 'xml:lang="fr"')),
    branch(chosen + fallback(b, 'Requires="x"')),
    branch(chosen, 'x:attr="v"'),
    branch(chosen + choice("u", c, 'x:attr="v"')),
    branch(chosen + fallback(b, 'r:id="value"')),
    branch(chosen + choice("x", a, 'm:MustUnderstand="notBound"')),
  ])("rejects malformed " + dialect + " alternative syntax (%#)", (body) => {
    expect(() => read(sheet(body))).toThrow(
      expect.objectContaining({ code: "corrupt" }),
    );
  });

  it.each([
    branch(choice("x", a), 'm:MustUnderstand="x"'),
    branch(chosen, 'm:MustUnderstand="x"'),
    branch(choice("u", a, 'm:MustUnderstand="x"') + fallback(b)),
    branch(choice("x", a) + fallback(b, 'm:MustUnderstand="x"')),
    branch(
      chosen + "<x:promote/>",
      'm:Ignorable="x" m:ProcessContent="x:promote"',
    ),
    branch("<u:row/>" + chosen, 'm:Ignorable="u"'),
    branch("<u:extLst/>" + chosen, 'm:Ignorable="u"'),
    branch(
      choice("u", '<x:wrap m:MustUnderstand="x">' + a + "</x:wrap>"),
      'm:Ignorable="x" m:ProcessContent="x:*"',
    ),
  ])(
    "reports a mismatch even when the resulting " +
      dialect +
      " values would look right (%#)",
    (body) => {
      expect(() => read(sheet(body))).toThrow(
        expect.objectContaining({ code: "unsupported" }),
      );
    },
  );

  it(
    "checks raw XML and limits, without resolving inactive " +
      dialect +
      " cells",
    () => {
      const inactive = (content: string) => () =>
        read(sheet(branch(chosen + fallback(content))));
      expect(inactive("<x:bad></x:oops>")).toThrow(
        expect.objectContaining({ code: "corrupt" }),
      );
      expect(inactive("x".repeat(32767 * 7 + 1))).toThrow(
        expect.objectContaining({ code: "limit" }),
      );
      expect(inactive("<x:b>".repeat(48) + "</x:b>".repeat(48))).toThrow(
        expect.objectContaining({ code: "limit" }),
      );
      expect(() =>
        read(sheet(branch(choice("u", "<alt:row/>") + fallback(a)))),
      ).toThrow(expect.objectContaining({ code: "conflict" }));
    },
  );
}

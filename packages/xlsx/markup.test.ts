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
}

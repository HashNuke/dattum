import { readFileSync } from "node:fs";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { expect, it } from "vitest";
import { decodeXlsx } from "./src/import.js";
import { scan, type Parts } from "./src/xml.js";
import { strict, transitional } from "./src/vocabulary.js";

const book = "xl/workbook.xml",
  style = "xl/styles.xml",
  sheet = "xl/worksheets/sheet1.xml";
const office = "http://schemas.microsoft.com/office/spreadsheetml/";
const mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const hint = office + "2009/9/ac",
  revision = office + "2014/revision",
  view = office + "2015/revision2";
const guid = "{00000000-0000-4000-8000-000000000001}";
const id = 'h:uid="' + guid + '"';
function declared(uri: string) {
  return 'xmlns:m="' + mc + '" xmlns:h="' + uri + '" m:Ignorable="h"';
}

for (const { dialect, sheetNS, relNS } of [strict, transitional]) {
  const original = (name: string) =>
    new Uint8Array(
      readFileSync(
        new URL(
          "./fixtures/" + name + "-" + dialect + ".xlsx",
          import.meta.url,
        ),
      ),
    );
  const control = original("dialect");
  function alter(part: string, old: string, value: string, source = control) {
    const files = unzipSync(source);
    const xml = strFromU8(files[part]);
    expect(xml.split(old), old).toHaveLength(2);
    files[part] = strToU8(xml.replace(old, value));
    return zipSync(files, { mtime: new Date(2000, 0, 1) });
  }
  async function allowed(bytes: Uint8Array<ArrayBuffer>) {
    const result = await decodeXlsx(bytes);
    expect(result.workbook).toEqual((await decodeXlsx(control)).workbook);
    expect(result.blocked).toEqual([]);
    expect(result.warnings.join()).toMatch(/office metadata/i);
    const parts = result.compatibility!.parts;
    expect(parts.length).toBeGreaterThan(0);
    for (const part of parts) {
      expect(part.blocksCopy).toBe(false);
      expect(Object.keys(part).sort()).toEqual(
        [
          "root",
          "index",
          "ignoredAttributes",
          "ignoredElements",
          "promoted",
          "extensions",
          "choices",
          "fallbacks",
          "noSelection",
          "skippedBranches",
          "blocksCopy",
        ].sort(),
      );
    }
    return result;
  }

  async function withheld(bytes: Uint8Array<ArrayBuffer>) {
    const result = await decodeXlsx(bytes);
    expect(result.blocked.join()).toMatch(/compatibility markup/i);
    expect(result.compatibility?.parts.some((p) => p.blocksCopy)).toBe(true);
  }

  const row = '<row r="1"';
  const descent = 'h:dyDescent="0.25"';
  const annotated = row + " " + declared(hint) + " " + descent;

  it.each([
    [sheet, row, annotated],
    [sheet, "<worksheet ", "<worksheet " + id + " " + declared(revision) + " "],
    [
      sheet,
      "<sheetData>",
      "<sheetFormatPr " +
        declared(hint) +
        ' defaultRowHeight="14" ' +
        descent +
        "/><sheetData>",
    ],
    [style, "<fonts ", '<fonts h:knownFonts="1" ' + declared(hint) + " "],
    [
      book,
      "<sheets>",
      "<bookViews " +
        declared(view) +
        "><workbookView " +
        id +
        "/></bookViews><sheets>",
    ],
  ])(
    "offers a confirmed " +
      dialect +
      " copy with an Office property on %s at %s",
    async (part, needle, value) => {
      const result = await allowed(alter(part, needle, value));
      expect(result.compatibility?.parts[0].ignoredAttributes).toBe(1);
    },
  );

  it.each([
    [row, annotated.replace("dyDescent", "dyDescent2")],
    [row, annotated.replace(hint, hint + "/new")],
    [row, row + " " + declared(hint) + ' h:knownFonts="0"'],
    [row, row + " " + declared(revision) + " " + id],
    [row, annotated + ' h:other="hidden"'],
    [row, annotated.replace(descent, 'h:other="hidden" ' + descent)],
    ["<worksheet ", "<worksheet " + id + " " + declared(view) + " "],
    ['<c r="B1"', '<c r="B1" ' + declared(hint) + " " + descent],
    [
      "<sheetData>",
      "<sheetData>" +
        annotated.replace('r="1"', 'r="0"').replace("<row", "<marker") +
        "/>",
    ],
  ])(
    "keeps a " +
      dialect +
      " near match or an unaccounted attribute blocked (%#)",
    async (needle, value) => {
      await withheld(alter(sheet, needle, value));
    },
  );

  it(
    "counts ignored properties once when a " + dialect + " part is shared",
    () => {
      const bytes = alter(sheet, row, annotated);
      const parts: Parts = new Map(Object.entries(unzipSync(bytes)));
      parts.compatibility = new Map();
      for (let i = 0; i < 2; i++)
        scan(parts, sheet, sheetNS, "worksheet", () => {});
      expect(parts.compatibility.get(sheet)?.ignoredAttributes).toBe(1);
    },
  );

  // Recognizing location or revision metadata must never change which
  // version the reader selects. Vary one physical condition per case.
  const pathNS = office + "2010/11/ac",
    x15 = office + "2010/11/main";
  const location =
    '<loc:absPath xmlns:loc="' + pathNS + '" url="file:///synthetic/"/>';
  const branch = '<m:Choice Requires="cap">' + location + "</m:Choice>";
  const path =
    '<m:AlternateContent xmlns:m="' +
    mc +
    '" xmlns:cap="' +
    x15 +
    '">' +
    branch +
    "</m:AlternateContent>";
  const revisionPtr = '<h:revisionPtr documentId="sample" revIDLastSave="0"/>';
  function inBook(body: string, ns = revision) {
    const base = alter(book, "<workbook ", "<workbook " + declared(ns) + " ");
    return alter(book, "<sheets>", body + "<sheets>", base);
  }
  it.each([
    path,
    revisionPtr,
    path + revisionPtr,
    revisionPtr + path,
    path.replace('Requires="cap"', 'Requires=" cap&#9;"'),
    path
      .replaceAll("cap", "other")
      .replaceAll("loc:", "z:")
      .replace("xmlns:loc=", "xmlns:z="),
    revisionPtr.replace(
      "/>",
      ' xmlns:g="' + office + '2016/revision10" g:uidLastSave="' + guid + '"/>',
    ),
    revisionPtr.replace(
      "/>",
      ' xmlns:c="' +
        office +
        '2016/revision6" c:coauthVersionLast="1" c:coauthVersionMax="2"/>',
    ),
  ])(
    "allows only the location and revision omission in " + dialect + " (%#)",
    async (body) => {
      const report = (await allowed(inBook(body))).compatibility!;
      expect(report.parts[0]).toMatchObject({
        root: "workbook",
        choices: 0,
        fallbacks: 0,
        noSelection: Number(body.includes("AlternateContent")),
        ignoredElements: Number(body.includes("revisionPtr")),
      });
    },
  );
  const addBranch = (extra: string) => path.replace(branch, branch + extra);
  it.each([
    path + path,
    revisionPtr + revisionPtr,
    path.replace(x15, x15 + "/v"),
    path.replace(pathNS, pathNS + "/v"),
    path.replace('Requires="cap"', 'Requires="cap h"'),
    path.replace('Requires="cap"', 'Requires="h"'),
    path.replace(" url=", " loc:url="),
    path.replace(" url=", ' h:other="1" url='),
    path.replace(" url=", ' m:MustUnderstand="h" url='),
    path.replace(' url="file:///synthetic/"', ""),
    path.replace("absPath", "absPaths"),
    path.replace(location, location + location),
    path.replace(location, ""),
    path.replace(
      location,
      location.replace("/>", "><sheetData/></loc:absPath>"),
    ),
    path.replace(location, "text" + location),
    path.replace(location, "<![CDATA[other]]>" + location),
    path.replace(branch, "<h:extra/>" + branch),
    path.replace("<m:Choice ", '<m:Choice h:private="x" '),
    path.replace("xmlns:cap=", 'm:Ignorable="h" xmlns:cap='),
    addBranch("<m:Fallback/>"),
    addBranch(branch),
    addBranch('<m:Choice Requires="h"/>'),
    path + "<h:other/>",
    "<h:other/>" + revisionPtr,
    revisionPtr.replace("revIDLastSave", "unknown"),
    revisionPtr.replace("documentId", "h:documentId"),
    revisionPtr.replace("/>", ' h:extra="1"/>'),
    revisionPtr.replace("/>", ' m:Ignorable="h"/>'),
    revisionPtr.replace("/>", "><h:other/></h:revisionPtr>"),
    revisionPtr.replace("/>", ">nonempty</h:revisionPtr>"),
    "<bookViews>" + revisionPtr + "</bookViews>",
  ])(
    "withholds a " +
      dialect +
      " copy when workbook metadata has a different shape (%#)",
    async (body) => {
      await withheld(inBook(body));
    },
  );
  it(
    "limits the path and revision checks to exact workbook owners in " +
      dialect,
    async () => {
      await withheld(inBook(revisionPtr, revision + "-other"));
      await withheld(alter(sheet, "<sheetData>", path + "<sheetData>"));
      await withheld(
        alter(book, "<sheets>", "<bookViews>" + path + "</bookViews><sheets>"),
      );
    },
  );
  it(
    "still fails malformed XML after a recognized " + dialect + " item",
    async () => {
      await expect(
        decodeXlsx(alter(book, "</workbook>", "<t></workbook>", inBook(path))),
      ).rejects.toMatchObject({ code: "corrupt" });
    },
  );

  it(
    "uses only XML whitespace around the " + dialect + " Requires prefix",
    async () => {
      // U+FEFF is a legal name character. JavaScript trim() would silently
      // change the prefix to another name bound to a different namespace.
      for (const prefix of ["\uFEFFcap", "cap\uFEFF"]) {
        const changed = path.replace(
          'Requires="cap"',
          'Requires="' + prefix + '"',
        );
        const bind = (uri: string) => "xmlns:" + prefix + '="' + uri + '" ';
        await withheld(
          inBook(
            changed.replace("xmlns:cap=", bind("urn:other") + "xmlns:cap="),
          ),
        );
        await allowed(
          inBook(
            changed
              .replace(x15, "urn:other")
              .replace("xmlns:cap=", bind(x15) + "xmlns:cap="),
          ),
        );
      }
    },
  );

  // Only the two default style names, with their own extension IDs.
  // Local names alone cannot distinguish default styles from extra content.
  const sid = "{EB79DEF2-80B8-43e5-95BD-54CBDDF9020C}",
    tid = "{9260A510-F301-46a8-8635-F512D64BE5F5}";
  const slicer =
    '<ext uri="' +
    sid +
    '"><s:slicerStyles xmlns:s="' +
    office +
    '2009/9/main" defaultSlicerStyle="Example"/></ext>';
  const timeline =
    '<ext uri="' +
    tid +
    '"><t:timelineStyles xmlns:t="' +
    x15 +
    '" defaultTimelineStyle="Example"/></ext>';
  const ext = (payload: string) => "<extLst>" + payload + "</extLst>";
  const styleList = (payload: string) =>
    alter(style, "</styleSheet>", ext(payload) + "</styleSheet>");

  it.each([slicer, timeline, slicer + timeline, timeline + slicer])(
    "allows " + dialect + " default style names without extra content (%#)",
    async (payload) => {
      const report = (await allowed(styleList(payload))).compatibility!;
      expect(report.parts[0]).toMatchObject({
        root: "styleSheet",
        extensions: 1,
      });
    },
  );
  it.each([
    "",
    slicer + slicer,
    timeline + timeline,
    slicer.replace(sid, tid),
    timeline.replace(tid, sid),
    slicer.replace("2009/9/main", "2009/9/ac"),
    timeline.replace("timelineStyles", "dxfs"),
    timeline.replace("defaultTimelineStyle", "defaultSlicerStyle"),
    '<ext uri="' + sid + '"/>',
    slicer.replace("<ext ", '<ext xmlns="urn:other" '),
    slicer.replace("defaultSlicerStyle", "s:defaultSlicerStyle"),
    slicer.replace(' defaultSlicerStyle="Example"', ""),
    slicer.replace("/>", "><s:slicerStyle/></s:slicerStyles>"),
    slicer.replace(" uri=", ' extra="1" uri='),
    slicer.replace("/>", ' foo="2"/>'),
    slicer.replace("</ext>", "<more/></ext>"),
    slicer.replace("/>", "><![CDATA[unknown]]></s:slicerStyles>"),
    slicer + "text",
    slicer + "<other/>",
    "<other/>" + slicer,
    '<ext uri="unknown"/>' + timeline,
    timeline + '<ext uri="unknown"/>',
    slicer + "</extLst>" + ext(timeline) + "<extLst>",
  ])(
    "withholds " +
      dialect +
      " stylesheet content outside the two defaults (%#)",
    async (payload) => {
      await withheld(styleList(payload));
    },
  );
  it(
    "limits the omitted " +
      dialect +
      " style list to a single direct root child",
    async () => {
      await withheld(
        alter(
          style,
          "</styleSheet>",
          ext(slicer) + ext(timeline) + "</styleSheet>",
        ),
      );
      await withheld(
        alter(
          style,
          "</styleSheet>",
          '<extLst xmlns:m="' +
            mc +
            '" m:Ignorable="x">' +
            slicer +
            "</extLst></styleSheet>",
        ),
      );
      await withheld(
        alter(
          style,
          ' applyNumberFormat="1"/>',
          ' applyNumberFormat="1">' + ext(slicer) + "</xf>",
        ),
      );
      await withheld(
        alter(sheet, "</worksheet>", ext(slicer) + "</worksheet>"),
      );
    },
  );

  it(
    "allows all three parts of the " +
      dialect +
      " Office specimen only after accounting for every omission",
    async () => {
      const result = await allowed(original("metadata"));
      expect(result.compatibility?.parts.map((p) => p.root)).toEqual([
        "workbook",
        "styleSheet",
        "worksheet",
      ]);
      expect(result.warnings.join()).toMatch(/workbook extensions/i);
      expect(
        result.warnings.filter((w) => /Office metadata/.test(w)),
      ).toHaveLength(1);
      expect(JSON.stringify(result.compatibility)).not.toMatch(
        /file:|orders|synthetic/i,
      );
      await withheld(
        alter(sheet, '<c r="B1"', '<c ac:new="1" r="B1"', original("metadata")),
      );
      await withheld(
        alter(
          sheet,
          "</worksheet>",
          "<extLst/></worksheet>",
          original("metadata"),
        ),
      );
      await withheld(
        alter(book, "<sheets>", "<xr:other/><sheets>", original("metadata")),
      );
      await withheld(
        alter(
          style,
          "</extLst>",
          '<ext uri="new"/></extLst>',
          original("metadata"),
        ),
      );
    },
  );

  it.each([
    [sheet, '<c r="B1"', '<c r="B1" vm="0"', /cell metadata/i],
    [sheet, '<c r="B1"', '<c r="B1" cm="1"', /cell metadata/i],
    [sheet, "<f>B1*2</f>", "<f>B1^2</f>", /formula/i],
    [
      book,
      "<extLst>",
      '<calcPr iterate="1"/><extLst>',
      /calculation settings/i,
    ],
    [
      book,
      "<extLst>",
      '<calcPr fullPrecision="false"/><extLst>',
      /calculation settings/i,
    ],
    [
      book,
      "<extLst>",
      '<definedNames><definedName name="Amount">Orders!$B$1</definedName></definedNames><extLst>',
      /defined names/i,
    ],
  ] as const)(
    "keeps unrelated restrictions on " + dialect + " copies (%#)",
    async (part, key, replacement, warning) => {
      const result = await decodeXlsx(
        alter(part, key, replacement, original("metadata")),
      );
      expect(result.compatibility?.parts.every((p) => !p.blocksCopy)).toBe(
        true,
      );
      expect(result.blocked.join()).toMatch(warning);
    },
  );
  it(
    "never permits a signed " +
      dialect +
      " copy on the basis of omitted metadata",
    async () => {
      const files = unzipSync(original("metadata"));
      const types = "[Content_Types].xml";
      files[types] = strToU8(
        strFromU8(files[types]).replace(
          "</Types>",
          '<Override PartName="/_xmlsignatures/sig1.xml" ContentType="application/vnd.openxmlformats-package.digital-signature-xmlsignature+xml"/></Types>',
        ),
      );
      files["_xmlsignatures/sig1.xml"] = strToU8("<marker/>");
      const result = await decodeXlsx(
        zipSync(files, { mtime: new Date(2000, 0, 1) }),
      );
      expect(result.compatibility?.parts.every((p) => !p.blocksCopy)).toBe(
        true,
      );
      expect(result.blocked.join()).toMatch(/signature/i);
    },
  );
  it(
    "preserves a " + dialect + " refusal beyond the 128 detailed parts",
    async () => {
      const files = unzipSync(original("metadata"));
      let sheets = "",
        links = "",
        types = "";
      for (let n = 2; n <= 128; n++) {
        const target = "worksheets/sheet" + n + ".xml";
        sheets +=
          '<sheet name="Tab' +
          n +
          '" sheetId="' +
          n +
          '" xmlns:via="' +
          relNS +
          '" via:id="r' +
          n +
          '"/>';
        links +=
          '<Relationship Type="' +
          relNS +
          '/worksheet" Id="r' +
          n +
          '" Target="' +
          target +
          '"/>';
        types +=
          '<Override PartName="/xl/' +
          target +
          '" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>';
        files["xl/" + target] = strToU8(
          '<worksheet xmlns="' +
            sheetNS +
            '" ' +
            declared(hint) +
            '><sheetFormatPr defaultRowHeight="15" h:dyDescent="0.2"/><sheetData/>' +
            (n === 128 ? "<extLst/>" : "") +
            "</worksheet>",
        );
      }
      function append(file: string, end: string, content: string) {
        files[file] = strToU8(
          strFromU8(files[file]).replace(end, content + end),
        );
      }
      append(book, "</sheets>", sheets);
      append("xl/_rels/workbook.xml.rels", "</Relationships>", links);
      append("[Content_Types].xml", "</Types>", types);
      const result = await decodeXlsx(
        zipSync(files, { mtime: new Date(2000, 0, 1) }),
      );
      expect(result.compatibility).toMatchObject({
        partCount: 130,
        truncated: true,
      });
      expect(result.compatibility?.parts).toHaveLength(128);
      expect(result.compatibility?.parts.every((p) => !p.blocksCopy)).toBe(
        true,
      );
      expect(result.blocked.join()).toMatch(/compatibility markup/i);
    },
  );
}

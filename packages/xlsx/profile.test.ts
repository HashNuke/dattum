import { readFileSync } from "node:fs";
import { expect, it } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { numberFormatAt, storedCells } from "@dattum/core";
import { decodeXlsx } from "./src/import.js";
const NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const S = "http://purl.oclc.org/ooxml/spreadsheetml/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const SR = "http://purl.oclc.org/ooxml/officeDocument/relationships";
const MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const workbook = "xl/workbook.xml",
  worksheet = "xl/worksheets/sheet1.xml",
  styles = "xl/styles.xml",
  labels = "xl/sharedStrings.xml",
  rels = "xl/_rels/workbook.xml.rels",
  root = "_rels/.rels";
function example(profile = "strict") {
  const files = unzipSync(
    new Uint8Array(
      readFileSync(
        new URL("./fixtures/dialect-" + profile + ".xlsx", import.meta.url),
      ),
    ),
  );
  function change(part: string, from: string | RegExp, to: string) {
    const xml = strFromU8(files[part]);
    const next = xml.replace(from, to);
    expect(next).not.toBe(xml);
    files[part] = strToU8(next);
  }
  return {
    files,
    change,
    read: () => decodeXlsx(zipSync(files, { mtime: new Date(2000, 0, 1) })),
  };
}
it.each(["strict", "transitional"])(
  "opens %s and describes exactly the ordinary parts it read",
  async (dialect) => {
    const result = await example(dialect).read();
    expect(result).toMatchObject({
      dialect,
      declaration: dialect,
      edition: "unknown",
      blocked: [],
    });
    expect(result.observedParts.map((p) => p.path).sort()).toEqual(
      [workbook, worksheet, styles, labels].sort(),
    );
    expect(
      result.observedParts.find((p) => p.path === worksheet),
    ).toMatchObject({
      owner: workbook,
      id: "first",
      type: (dialect === "strict" ? SR : R) + "/worksheet",
      contentType:
        "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml",
    });
    const sheet = result.workbook.sheets[0];
    expect(sheet.name).toBe("Orders");
    expect([...storedCells(sheet)].map((c) => c.value)).toEqual([
      "Coffee",
      5,
      { formula: "B1*2", cached: 10 },
      true,
      0.125,
      S,
      NS,
    ]);
    expect(
      numberFormatAt(result.workbook, { sheetId: sheet.id, row: 0, column: 4 }),
    ).toBe("0.00%");
  },
);
it("reads relocated parts from their actual relationship owners only", async () => {
  const { files, change, read } = example();
  const moved = "reports/book/Orders.main",
    link = "reports/book/_rels/Orders.main.rels";
  const names = {
    [workbook]: moved,
    [rels]: link,
    [labels]: "labels.xml",
    [styles]: "layout/data.dat",
    [worksheet]: "reports/tab/Monthly%20Orders.xml",
  };
  for (const [from, to] of Object.entries(names)) {
    files[to] = files[from];
    delete files[from];
    if (from !== rels) change("[Content_Types].xml", "/" + from, "/" + to);
  }
  change(root, workbook, "/reports/book/Orders.main");
  change(link, "sharedStrings.xml", "../../labels.xml");
  change(link, "styles.xml", "/layout/data.dat");
  change(link, "worksheets/sheet1.xml", "../TAB/Monthly%20orders.xml");
  const result = await read();
  expect(result.observedParts.find((p) => p.id === "first")).toMatchObject({
    path: names[worksheet],
    owner: moved,
  });
  expect(result.workbook).toEqual((await example().read()).workbook);
});
it("preserves literal XML-looking text and formula tokens as imported data", async () => {
  const { change, read } = example();
  change(
    worksheet,
    '<c r="C1"><f>B1*2</f><v>10</v>',
    '<c r="C1" t="str"><f>"' + NS + '"</f><v>' + NS + "</v>",
  );
  const result = await read();
  expect([...storedCells(result.workbook.sheets[0])][2].value).toEqual({
    formula: '"' + NS + '"',
    cached: NS,
  });
  expect(result.blocked.join()).toMatch(/formula/i);
});
it("resolves aliases in the active scope, without requiring the r prefix", async () => {
  const { change, read } = example("transitional");
  change(
    workbook,
    'r:id="first"',
    'xmlns:x="' + R + '" xmlns:r="urn:other" x:id="first"',
  );
  change(
    worksheet,
    '<c r="B1"><v>5</v></c>',
    '<z:c xmlns:z="' + NS + '" r="B1"><z:v>5</z:v></z:c>',
  );
  expect((await read()).workbook).toEqual((await example().read()).workbook);
});
it.each(["strict", "transitional"])(
  "keeps an absent %s declaration explicit",
  async (dialect) => {
    const { change, read } = example(dialect);
    change(workbook, ' conformance="' + dialect + '"', "");
    const result = await read();
    expect(result.declaration).toBe("undeclared");
    expect(result.dialect).toBe(dialect);
    expect(result.warnings.join().includes("undeclared")).toBe(
      dialect === "strict",
    );
  },
);
it.each([
  [root, SR, R],
  [workbook, S, NS],
  [workbook, SR, R],
  [workbook, 'conformance="strict"', 'conformance="transitional"'],
  [workbook, 'conformance="strict"', 'conformance=""'],
  [worksheet, S, NS],
  [labels, S, NS],
  [styles, S, NS],
  [rels, SR, R],
  [worksheet, '<c r="A1"', '<c xmlns="' + NS + '" r="A1"'],
  [worksheet, '<row r="2">', '<row xmlns="' + NS + '" r="2">'],
  [worksheet, "<v>5</v>", '<v xmlns="' + NS + '">5</v>'],
  [styles, "<cellXfs", '<cellXfs xmlns="' + NS + '"'],
  [labels, "<si>", '<si xmlns="' + NS + '">'],
  [
    workbook,
    'via:id="first"',
    'xmlns:bad="' + R + '" bad:id="another" via:id="first"',
  ],
] as const)(
  "rejects a contradicting dialect signal in %s (%#)",
  async (part, before, after) => {
    const { change, read } = example();
    change(part, before, after);
    await expect(read()).rejects.toMatchObject({ code: "conflict" });
  },
);
it.each(["strict", "transitional"])(
  "refuses unsupported typed dates even in empty cells and conflicting date semantics in %s",
  async (profile) => {
    for (const replacement of [
      '<c r="B1" t="d"/>',
      '<c r="B1" t="d"><v>2026-01-03</v></c>',
    ]) {
      const { change, read } = example(profile);
      change(worksheet, '<c r="B1"><v>5</v></c>', replacement);
      await expect(read()).rejects.toMatchObject({ code: "unsupported" });
    }
    const { change, read } = example(profile);
    change(
      workbook,
      "<sheets>",
      '<workbookPr dateCompatibility="false"/><sheets>',
    );
    await expect(read()).rejects.toMatchObject({ code: "unsupported" });
  },
);
it("allows opaque extensions and non-grid absPath choices without consuming them", async () => {
  const { change, read } = example();
  change(
    workbook,
    "<sheets>",
    '<m:AlternateContent xmlns:m="' +
      MC +
      '" xmlns:x="urn:extra"><m:Choice Requires="x"><x:absPath url="/tmp"/></m:Choice></m:AlternateContent><sheets>',
  );
  change(
    worksheet,
    "<worksheet ",
    '<worksheet xmlns:m="' +
      MC +
      '" xmlns:x="urn:test" m:Ignorable="x" x:flag="ok" ',
  );
  change(
    worksheet,
    "</worksheet>",
    '<extLst><ext uri="urn:example"><row xmlns="' +
      NS +
      '"/></ext></extLst></worksheet>',
  );
  expect((await read()).workbook).toEqual((await example().read()).workbook);
});
it.each([
  ['m:MustUnderstand="z"', "unsupported"],
  ['m:ProcessContent="z:wrap"', "corrupt"],
  ['m:Ignorable="m"', "corrupt"],
])(
  "distinguishes a capability mismatch from a malformed declaration in %s",
  async (directive, code) => {
    const { change, read } = example();
    change(
      worksheet,
      "<worksheet ",
      '<worksheet xmlns:m="' +
        MC +
        '" xmlns:z="urn:unknown" ' +
        directive +
        " ",
    );
    await expect(read()).rejects.toMatchObject({ code });
  },
);
it("discloses a dropped row in an alternative without an eligible choice", async () => {
  const { change, read } = example();
  change(
    worksheet,
    /<row r="2">[\s\S]*?<\/row>/,
    '<m:AlternateContent xmlns:m="' +
      MC +
      '" xmlns:x="urn:extra"><m:Choice Requires="x">$&</m:Choice></m:AlternateContent>',
  );
  const result = await read();
  const flat = example();
  flat.change(worksheet, /<row r="2">[\s\S]*?<\/row>/, "");
  expect(result.workbook).toEqual((await flat.read()).workbook);
  expect(result.blocked.join()).toMatch(/compatibility markup/i);
});

it("does not mistake a nested alias for the approved vocabulary", async () => {
  const { change, read } = example();
  change(worksheet, '<row r="2">', '<row xmlns:q="' + NS + '" r="2">');
  change(worksheet, "<t>" + S + "</t>", "<q:t>" + S + "</q:t>");
  await expect(read()).rejects.toMatchObject({ code: "conflict" });
});
it("will not discard a required workbook value hidden under a choice", async () => {
  const { change, read } = example();
  change(
    workbook,
    /<sheets>.*<\/sheets>/,
    '<m:AlternateContent xmlns:m="' +
      MC +
      '" xmlns:x="urn:other"><m:Choice Requires="x">$&</m:Choice></m:AlternateContent>',
  );
  await expect(read()).rejects.toMatchObject({ code: "corrupt" });
});
it("will not interpret known cell content under an unrecognized namespace", async () => {
  const { change, read } = example("transitional");
  change(worksheet, '<c r="B1">', '<c xmlns="urn:unknown" r="B1">');
  await expect(read()).rejects.toMatchObject({ code: "unsupported" });
});
it("rejects unresolved compatibility prefixes even when the branch is otherwise unused", async () => {
  const { change, read } = example();
  change(
    worksheet,
    "<worksheet ",
    '<worksheet xmlns:mc="' + MC + '" mc:Ignorable="bogus" ',
  );
  await expect(read()).rejects.toMatchObject({ code: "corrupt" });
});
it("accepts a known MustUnderstand prefix and scoped unused extensions", async () => {
  const { change, read } = example();
  change(
    worksheet,
    "<worksheet ",
    '<worksheet xmlns:mc="' +
      MC +
      '" xmlns:u="' +
      S +
      '" mc:MustUnderstand="u" ',
  );
  const result = await read();
  expect(result.workbook).toEqual((await example().read()).workbook);
});

it.each([
  [worksheet, /<f>B1\*2<\/f>/, '<x:wrap xmlns:x="urn:required">$&</x:wrap>'],
  [
    worksheet,
    /<row r="2">[\s\S]*?<\/row>/,
    '<x:wrap xmlns:x="urn:required">$&</x:wrap>',
  ],
  [labels, /<t>Coffee<\/t>/, '<x:r xmlns:x="urn:required">$&</x:r>'],
  [worksheet, 't="s"', 'xmlns:x="' + S + '" x:t="s"'],
  [worksheet, 't="b"', 'xmlns:x="urn:required" x:t="b"'],
  [worksheet, 't="b"', 'xmlns:x="' + SR + '" x:t="b"'],
] as const)(
  "never drops content inside unknown required elements or confuses namespaced attributes with valid ones in %s (%#)",
  async (file, before, after) => {
    const { change, read } = example();
    change(file, before, after);
    await expect(read()).rejects.toMatchObject({ code: "unsupported" });
  },
);
it("handles empty compatibility lists, local aliases and the end of ignorable scope", async () => {
  const { change, read } = example("transitional");
  change(
    worksheet,
    "<worksheet ",
    '<worksheet xmlns:m="' + MC + '" m:Ignorable="" m:MustUnderstand="   " ',
  );
  change(
    worksheet,
    '<row r="1">',
    '<row xmlns:a="urn:optional" m:Ignorable="a" r="1" a:flag="true">',
  );
  change(worksheet, '<c r="A1"', '<a:row/><c a:hint="extra" r="A1"');
  expect((await read()).workbook).toEqual((await example().read()).workbook);
  change(
    worksheet,
    '<row r="2">',
    '<row xmlns:a="urn:optional" r="2" a:flag="true">',
  );
  await expect(read()).rejects.toMatchObject({ code: "unsupported" });
});

it("reports opaque workbook metadata without suppressing a confirmed data-only copy", async () => {
  const { change, read } = example();
  change(
    workbook,
    "</workbook>",
    '<extLst><ext uri="urn:opaque"/></extLst></workbook>',
  );
  const result = await read();
  expect(result.warnings.join()).toMatch(/workbook extensions/i);
  expect(result.blocked).toEqual([]);
});

it.each([
  "<extLst/>",
  '<q:skip xmlns:q="urn:optional" xmlns:m="' + MC + '" m:Ignorable="q"/>',
  '<sheetFormatPr xmlns:q="urn:optional" xmlns:m="' +
    MC +
    '" m:Ignorable="q" q:test="opaque"/>',
])(
  "discloses discarded markup on the sheet before a data-only export (%#)",
  async (markup) => {
    const { change, read } = example();
    change(worksheet, "</worksheet>", markup + "</worksheet>");
    const result = await read();
    expect(result.blocked.join()).toMatch(/compatibility markup/i);
    expect(result.workbook).toEqual((await example().read()).workbook);
  },
);

it("does not mistake an extra child of an alternative for a workbook extension", async () => {
  const { change, read } = example();
  change(
    workbook,
    "<sheets>",
    '<m:AlternateContent xmlns:m="' +
      MC +
      '" xmlns:x="urn:optional"><m:Choice Requires="x"/><extLst/></m:AlternateContent><sheets>',
  );
  await expect(read()).rejects.toMatchObject({ code: "corrupt" });
});

it.each(["strict", "transitional"])(
  "keeps projected %s cell values but refuses an edited copy when a wrapper was lost",
  async (dialect) => {
    const { change, read } = example(dialect);
    change(
      worksheet,
      /<row r="2">[\s\S]*?<\/row>/,
      '<q:content xmlns:mc="' +
        MC +
        '" xmlns:q="urn:wrap" mc:Ignorable="q" mc:ProcessContent="q:content">$&</q:content>',
    );
    const result = await read();
    expect(result.workbook).toEqual((await example(dialect).read()).workbook);
    expect(result.blocked.join()).toMatch(/compatibility markup/i);
  },
);

it.each(["m", " "])(
  "rejects a malformed Choice requirement %j",
  async (name) => {
    const { change, read } = example();
    change(
      workbook,
      "<sheets>",
      '<m:AlternateContent xmlns:m="' +
        MC +
        '"><m:Choice Requires="' +
        name +
        '"/></m:AlternateContent><sheets>',
    );
    await expect(read()).rejects.toMatchObject({ code: "corrupt" });
  },
);

it.each(['x:q="1" z:id="1"', 'z:id="1" x:q="1"'])(
  "detects a surviving dialect conflict regardless of other unsupported attributes (%s)",
  async (attrs) => {
    function check(ignored: string) {
      const { change, read } = example();
      change(
        worksheet,
        "<worksheet ",
        '<worksheet xmlns:m="' +
          MC +
          '" xmlns:x="urn:optional" xmlns:z="' +
          R +
          '" m:Ignorable="' +
          ignored +
          '" ' +
          attrs +
          " ",
      );
      return read();
    }
    await expect(check("")).rejects.toMatchObject({ code: "conflict" });
    await expect(check("x")).rejects.toMatchObject({ code: "conflict" });
    await expect(check("z")).rejects.toMatchObject({ code: "unsupported" });
    expect((await check("x z")).blocked.join()).toMatch(
      /compatibility markup/i,
    );
  },
);

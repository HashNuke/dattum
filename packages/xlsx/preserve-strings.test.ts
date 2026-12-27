import { strFromU8, strToU8 } from "fflate";
import { expect, it } from "vitest";
import { strict, transitional } from "./src/vocabulary.js";
import { stringTable } from "./src/preserve-strings.js";
import { PreservationIssue } from "./src/preserve-xml.js";

const milk = "<si><t>Milk</t></si>",
  water = '<si><t xml:space="preserve">W&#97;ter</t></si>',
  tea = "<si><t>Tea</t></si>";
const original = [milk, tea, water];
const head =
  '\ufeff<sst xmlns="' + strict.sheetNS + '" count="5" uniqueCount = \'003\'>';
const xml = head + "\r\n" + original.join("\r\n") + "\r\n</sst>";
const source = new Map([
  [0, "Milk"],
  [1, "Tea"],
  [2, "Water"],
]);
function rewrite(
  names: string[],
  doc = xml,
  used = source,
  refs = 5,
  capacity = 9999,
) {
  const budget = { remaining: capacity };
  const result = stringTable(
    strToU8(doc),
    strict,
    { source: used, wanted: new Set(names), references: refs },
    budget,
  );
  return {
    text: new TextDecoder("utf-8", { ignoreBOM: true }).decode(result.bytes),
    positions: result.positions,
    remaining: budget.remaining,
  };
}

it("keeps surviving bytes and the original counter spellings on a label swap", () => {
  const { text, positions } = rewrite(["Water", "Tea", "Milk"]);
  expect(text).toBe(xml);
  expect(positions).toEqual(
    new Map([
      ["Milk", 0],
      ["Tea", 1],
      ["Water", 2],
    ]),
  );
});
it("moves a complete tail item and changes only the unique counter when merging", () => {
  const { text, positions } = rewrite(["Water", "Tea"]);
  expect(text).toBe(
    xml.replace(water, "").replace(milk, water).replace("003", "2"),
  );
  expect(positions?.get("Water")).toBe(0);
});
it("fills an existing slot without dropping t attributes", () => {
  const { text } = rewrite(["Milk", "Tea", "Café & 🫖"]);
  expect(text).toBe(xml.replace("W&#97;ter", "Café &amp; 🫖"));
});
it("appends escaped plain items under the root prefix without inventing counts", () => {
  const value =
    '<q:sst xmlns:q="' +
    transitional.sheetNS +
    '"><q:si><q:t>Tea</q:t></q:si></q:sst>';
  const result = stringTable(strToU8(value), transitional, {
    source: new Map([[0, "Tea"]]),
    wanted: new Set(["Tea", "=2+2", "_x0041_"]),
    references: 3,
  });
  expect(strFromU8(result.bytes)).toBe(
    value.replace(
      "</q:sst>",
      "<q:si><q:t>=2+2</q:t></q:si><q:si><q:t>_x005F_x0041_</q:t></q:si></q:sst>",
    ),
  );
});
it("updates the true attribute after a quoted namespace lookalike", () => {
  const tricky = xml.replace(
    'count="5"',
    'xmlns:x="urn:example uniqueCount=\'003\'" count="5"',
  );
  const { text } = rewrite(["Milk", "Tea", "Water", "Coffee", "Cocoa"], tricky);
  expect(text).toBe(
    tricky
      .replace(" = '003'", " = '5'")
      .replace("</sst>", "<si><t>Coffee</t></si><si><t>Cocoa</t></si></sst>"),
  );
});
it("measures XML expansion against the remaining package bytes", () => {
  const label = ["Milk", "Tea", "Water", "&".repeat(900)];
  const size = strToU8(rewrite(label).text).length;
  expect(rewrite(label, xml, source, 5, size).remaining).toBe(0);
  expect(() => rewrite(label, xml, source, 5, size - 1)).toThrow(
    expect.objectContaining({ code: "limit" }),
  );
});
it.each([
  [
    "orphan",
    xml,
    new Map([
      [0, "Milk"],
      [2, "Water"],
    ]),
    5,
  ],
  [
    "unresolved",
    xml,
    new Map([
      [0, "Milk"],
      [1, "Tea"],
      [3, "Water"],
    ]),
    5,
  ],
  [
    "wrong source",
    xml,
    new Map([
      [0, "Water"],
      [1, "Tea"],
      [2, "Milk"],
    ]),
    5,
  ],
  ["wrong count", xml, source, 4],
  ["missing counter", xml.replace('count="5"', ""), source, 5],
  [
    "empty",
    xml.replace("Milk", ""),
    new Map([
      [0, ""],
      [1, "Tea"],
      [2, "Water"],
    ]),
    5,
  ],
  ["comment", xml.replace("Milk", "Mi<!--private-->lk"), source, 5],
  ["comment in si", xml.replace("<t>Milk", "<!--private--><t>Milk"), source, 5],
  ["CDATA", xml.replace("Milk", "<![CDATA[Milk]]>"), source, 5],
  [
    "duplicate",
    xml.replace("Milk", "T&#101;a"),
    new Map([
      [0, "Tea"],
      [1, "Tea"],
      [2, "Water"],
    ]),
    5,
  ],
] as const)("refuses %s for a shared table edit", (_name, doc, used, count) => {
  expect(() => rewrite(["Tea", "Water"], doc, used, count)).toThrow(
    PreservationIssue,
  );
});
it("leaves a previously eligible table alone for an unrelated edit", () => {
  const doc = strToU8(xml.replace("Milk", "Mi<!--private-->lk"));
  const result = stringTable(doc, strict);
  expect(result.count).toBe(3);
  expect(result.bytes).toBe(doc);
  expect(result.positions).toBeUndefined();
});

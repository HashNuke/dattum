import { expect, it } from "vitest";
import { indexNames, relationshipPath } from "./src/part-name.js";

it("resolves absolute and owner-relative paths by package identity, retaining physical names", () => {
  const book = "nested/Books/Data.xml",
    sheet = "nested/Tabs/Q1%20Sales.xml";
  const names = indexNames([
    "[Content_Types].xml",
    "nested/",
    "_rels/.rels",
    book,
    sheet,
    "nested/Books/_rels/Data.xml.rels",
    "root.xml",
    "%C3%A9.xml",
    "%252E.xml",
    "a%3Fb.xml",
  ]);
  expect(names.resolve("", "nested/books/data.xml")).toBe(book);
  expect(names.resolve(book, "../tabs/./Q1%20sales.xml")).toBe(sheet);
  expect(names.resolve(book, "/NESTED/TABS/Q1%20SALES.XML")).toBe(sheet);
  expect(names.resolve(book, "../../root.xml")).toBe("root.xml");
  expect(names.resolve("", "é.xml")).toBe("%C3%A9.xml");
  expect(names.resolve("", "%c3%a9.xml")).toBe("%C3%A9.xml");
  expect(names.resolve("", "%252e.xml")).toBe("%252E.xml");
  expect(names.resolve("", "a%3fb.xml")).toBe("a%3Fb.xml");
  expect(relationshipPath(book)).toBe("nested/Books/_rels/Data.xml.rels");
  expect(relationshipPath("root.xml")).toBe("_rels/root.xml.rels");
  expect(relationshipPath("")).toBe("_rels/.rels");
  expect(names.owner("_RELS/.rels")).toBe("");
  expect(names.owner("nested/Books/_rels/data.xml.RELS")).toBe(book);
  expect(names.owner(sheet)).toBeUndefined();
  expect(names.resolve("", "missing.xml")).toBeUndefined();
});
it("never guesses among ambiguous paths or percent-encoded aliases", () => {
  for (const files of [
    ["a", "A"],
    ["%C3%A9", "é"],
    ["a", "A/b"],
    ["A/b", "a"],
    ["a.", "a"],
    ["a//b"],
    ["a/.."],
    ["%41"],
    ["a/%2F"],
    [".,/a%5c"],
    ["%"],
    ["%C3"],
    ["..."],
    ["a b"],
    ["\\absolute"],
    ["%20."],
    ["a#b"],
    ["q?"],
    ["[file]"],
  ]) {
    expect(() => indexNames(files), files.join(",")).toThrow();
  }
  expect(() =>
    indexNames(["x/_rels/b.xml.rels"]).owner("x/_rels/b.xml.rels"),
  ).toThrow();
});
it("keeps all internal targets in the archive and never treats a relationship part as a target", () => {
  const names = indexNames([
    "_rels/.rels",
    "a/b.xml",
    "a/_rels/b.xml.rels",
    "[Content_Types].xml",
  ]);
  for (const target of [
    "",
    "../../a/b.xml",
    "/../a/b.xml",
    "..",
    ".",
    "./",
    "/",
    "//x",
    "/a/",
    "../a/.",
    "b.xml/..",
    "../a//b.xml",
    "../%2e/a",
    "a%2fb",
    "a%5Cb",
    "c:d",
    "a b",
    "a?b",
    "file#sub",
    "b\\c",
    "../[Content_Types].xml",
    "/_rels/.rels",
    "_rels/b.xml.rels",
  ])
    expect(() => names.resolve("a/b.xml", target), target).toThrow();
});

it("applies the same IRI character limits to literal and encoded UTF-8", () => {
  for (const bad of [
    "%C2%80",
    "\u0080",
    "\ue000",
    "%EE%80%80",
    "\uffff",
    "%ef%bf%bf",
    "\u{10ffff}",
    "%F4%8F%BF%BF",
  ])
    expect(() => indexNames([bad]), bad).toThrow();
  expect(indexNames(["%F0%9F%9A%8C.xml"]).resolve("", "🚌.xml")).toBe(
    "%F0%9F%9A%8C.xml",
  );
});

it.each(["\u2028", "\u2029", "%E2%80%A8", "%E2%80%A9"])(
  "identifies relationship owners across IRI segments containing %s",
  (dir) => {
    const owner = dir + "/sheet.xml",
      rel = relationshipPath(owner);
    const names = indexNames([owner, rel]);
    expect(names.owner(rel)).toBe(owner);
    expect(() => names.resolve("", rel)).toThrow();
  },
);

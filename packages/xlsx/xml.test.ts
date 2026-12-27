import { expect, it } from "vitest";
import { scan, sheetNS } from "./src/xml.js";

it("pairs full XML paths across repeated names at the same depth and different parents", () => {
  const value = "x".repeat(16500);
  const cell =
    '<c t="inlineStr"><is><t>' +
    value +
    "</t><r><t>run</t></r></is></c><c><v>42</v></c>";
  const xml =
    '<worksheet xmlns="' +
    sheetNS +
    '"><sheetData><row>' +
    cell.repeat(6) +
    '</row></sheetData><extLst><ext uri="test"><p:row xmlns:p="urn:other"><p:t/></p:row></ext></extLst></worksheet>';
  const opened: string[] = [],
    seen: string[] = [];
  scan(
    new Map([["sheet", new TextEncoder().encode(xml)]]),
    "sheet",
    sheetNS,
    "worksheet",
    (path) => opened.push(path),
    (path, text) => {
      expect(path).toBe(opened.pop());
      if (text) seen.push(path + " " + text.length);
    },
  );
  expect(opened).toEqual([]);
  const cellPath = "worksheet/sheetData/row/c";
  expect(seen).toEqual(
    Array.from({ length: 6 }, () => [
      cellPath + "/is/t 16500",
      cellPath + "/is/r/t 3",
      cellPath + "/v 2",
    ]).flat(),
  );
});

it("does not reuse xf under a different parent at the same depth", () => {
  const xml =
    '<styleSheet xmlns="' +
    sheetNS +
    '"><cellStyleXfs><xf/></cellStyleXfs><cellXfs><xf/></cellXfs></styleSheet>';
  const entries: string[] = [];
  scan(
    new Map([["styles", new TextEncoder().encode(xml)]]),
    "styles",
    sheetNS,
    "styleSheet",
    (path) => {
      if (path.endsWith("/xf")) entries.push(path);
    },
  );
  expect(entries).toEqual([
    "styleSheet/cellStyleXfs/xf",
    "styleSheet/cellXfs/xf",
  ]);
});

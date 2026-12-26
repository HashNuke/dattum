import { expect, it } from "vitest";
import { parseEntryText, entryText } from "./src/entry-text.js";

it("infers only invariant arithmetic input and exact Boolean words", () => {
  for (const [source, expected] of [
    ["", undefined],
    ["'", ""],
    ["''12", "'12"],
    ["'15", "15"],
    ["'TRUE", "TRUE"],
    ["'=A1", "=A1"],
    ["FALSE", false],
    ["tRuE", true],
    ["-0", 0],
    ["+12", 12],
    [".125", 0.125],
    ["-.75", -0.75],
    ["1e+21", 1e21],
    ["-1.25E3", -1250],
    ["0.0000000000000001234", 1.234e-16],
    ["123456789012345", 123456789012345],
    ["0.00e1000", 0],
  ] as const)
    expect(parseEntryText(source), source).toBe(expected);
  for (const source of [
    "007",
    "-001",
    "0123.0",
    "001e9",
    "000",
    " 15",
    "15 ",
    "TRUE ",
    "3\n",
    "5.",
    "0xAA",
    "１",
    "NaN",
    "Infinity",
    "12.5%",
    "$12",
    "2026-03-08",
    "1,250",
    "1e",
    "-1e309",
    "1e-500",
    "3e-324",
    "7e-324",
    "1.23456789012345e-320",
    "1234567890123456",
    "0.1234567890123456",
    "9".repeat(10000),
    "=1+2",
    "=SUM(A1:A2)",
    "+SUM(A1:A2)",
    "@A2",
    "one\ntwo",
  ])
    expect(parseEntryText(source)).toBe(source);
});

it("quotes literal text that would change on a second edit and retains precise host numbers", () => {
  for (const s of [
    "",
    "'",
    "''",
    "'2",
    "2",
    "007",
    "0.1",
    "TRUE",
    "False",
    "=A1",
    "=2+2",
    "literal",
    "\t",
    "1e999",
  ]) {
    expect(parseEntryText(entryText(s))).toBe(s);
  }
  expect(entryText("=1+2")).toBe("'=1+2");
  expect(entryText("007")).toBe("007");
  expect(entryText(false)).toBe("FALSE");
  for (const n of [
    0.1 + 0.2,
    0.125,
    1e21,
    Number.MAX_VALUE,
    Number.MIN_VALUE,
    1000000000000001,
  ]) {
    expect(parseEntryText(entryText(n), n)).toBe(n);
  }
  expect(parseEntryText("0.30000000000000004")).toBe("0.30000000000000004");
});

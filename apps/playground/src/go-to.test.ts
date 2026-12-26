import { expect, it } from "vitest";
import { parseDestination } from "./go-to";

it.each(["A1", " A1 ", "a1", "$a$1", "A$1", "$A1"])(
  "normalizes the local destination %s",
  (input) => {
    expect(parseDestination(input)).toEqual({ row: 0, column: 0 });
  },
);
it("accepts the last legal address", () => {
  expect(parseDestination("$xfd$1048576")).toEqual({
    row: 1048575,
    column: 16383,
  });
});
it.each([
  "",
  "A0",
  "XFE1",
  "A1048577",
  "A1:B2",
  "!B2",
  "Sheet!A3",
  "1",
  "B",
  "A01",
  "B 2",
  "A$$1",
  "£D1",
  "ß2",
  "$A$1$",
  "=A1",
  "A+1",
  "a$ $1",
])("rejects a malformed local address %s", (input) => {
  expect(() => parseDestination(input)).toThrow(/A1 through XFD1048576/);
});

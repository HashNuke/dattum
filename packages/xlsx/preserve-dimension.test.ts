import { strToU8 } from "fflate";
import { expect, it } from "vitest";
import { parseAddress } from "@dattum/core";
import {
  preservedDimension,
  verifyDimensions,
} from "./src/preserve-dimension.js";
import { changeXml } from "./src/preserve-xml.js";

const single = '<dimension ref="B3"/>';
const expanded = '<dimension ref="B2:F9"/>';
function measure(tag: string, cells = ["B3"], leading = "") {
  let saved: ReturnType<typeof preservedDimension> | undefined;
  const bytes = strToU8(
    '<worksheet xmlns="urn:sheet" xmlns:s="urn:sheet" xmlns:f="urn:other">' +
      leading +
      tag +
      "</worksheet>",
  );
  changeXml(bytes, {
    close(node, edit) {
      if (node.path === "worksheet/dimension")
        saved = preservedDimension(node, edit);
    },
  });
  for (const address of cells) saved?.record(parseAddress(address));
  return saved?.finish();
}

it.each([
  single,
  "<dimension  ref = 'B3'></dimension>",
  '<s:dimension\n ref="B3" />',
  single.replace("/>", " ".repeat(256 - single.length) + "/>"),
])("keeps the original bounded spelling of %s", (tag) => {
  const proof = measure(tag);
  expect(proof?.bytes).toEqual(strToU8(tag));
  expect(verifyDimensions([proof, undefined], [measure(tag), undefined])).toBe(
    1,
  );
});

it.each([
  "<dimension/>",
  '<dimension ref="B&#51;"/>',
  '<dimension ref="B3" xmlns="urn:sheet"/>',
  '<dimension f:ref="B3"/>',
  '<dimension ref="B3" f:x="a"/>',
  '<dimension ref="B3"> </dimension>',
  '<dimension ref="B3"><!--x--></dimension>',
  '<dimension ref="B3"><![CDATA[]]></dimension>',
  '<dimension ref="B3"><x/></dimension>',
  single.replace("/>", " ".repeat(257 - single.length) + "/>"),
  ...["B3:B3", "B3:A1", "b3", "$B$3", "Other!B3", "B:B", "B03", " B3", ""].map(
    (ref) => '<dimension ref="' + ref + '"/>',
  ),
])("refuses ambiguous or unsupported source spelling %s", (tag) => {
  expect(() => measure(tag)).toThrow(/^worksheet$/);
});

it("requires every edge to be reached, including on an otherwise empty sheet", () => {
  expect(measure(expanded, ["F2", "B9"])).toBeDefined();
  for (const cells of [
    [],
    ["B2", "E9"],
    ["C2", "F9"],
    ["B3", "F9"],
    ["F2", "B8"],
    ["B2", "A5", "F9"],
  ]) {
    expect(() => measure(expanded, cells)).toThrow(/^worksheet$/);
  }
  expect(
    measure('<dimension ref="XFD1048576"/>', ["XFD1048576"]),
  ).toBeDefined();
});

it("compares the order, location and exact tag bytes independently of coordinates", () => {
  const a = measure(single);
  expect(verifyDimensions([undefined], [undefined])).toBe(0);
  for (const other of [
    [],
    [undefined, undefined],
    [undefined, a],
    [a, a],
    [measure(single, ["B3"], " "), undefined],
    [measure("<dimension ref='B3'/>"), undefined],
    [measure('<dimension  ref="B3"/>'), undefined],
  ]) {
    expect(() => verifyDimensions([a, undefined], other)).toThrow(
      /^verification$/,
    );
  }
});

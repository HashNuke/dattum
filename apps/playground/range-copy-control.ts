import assert from "node:assert/strict";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";

const orders = "xl/worksheets/sheet1.xml",
  catalog = "xl/worksheets/sheet2.xml";

/** This control has exactly one contrary byte inside the package. Keep
 * the layout, labels, formula caches and order of all other parts. */
export function staleRange(source: Buffer) {
  const parts = unzipSync(source);
  const xml = strFromU8(parts[catalog]);
  const stale = xml.replace('ref="A1:F9"', 'ref="A1:F8"');
  assert.notEqual(stale, xml);
  parts[catalog] = strToU8(stale);
  return Buffer.from(zipSync(parts, { mtime: new Date(2000, 0, 1) }));
}

/** Independently enumerate the entire allowed delta for exact-ranges.
 * Compare uncompressed bytes, including whitespace and range tags.
 * ZIP headers may change when an edited copy is repacked. */
export function checkRangeCopy(
  input: Buffer,
  result: Buffer,
  kind: "number" | "merge",
) {
  const expected = unzipSync(input);
  const replace = (path: string, before: string | RegExp, after: string) => {
    const original = strFromU8(expected[path]);
    const next = original.replace(before, after);
    assert.notEqual(next, original, path);
    expected[path] = strToU8(next);
  };
  replace(
    "xl/workbook.xml",
    "</sheets>",
    '</sheets><calcPr fullCalcOnLoad="1"/>',
  );
  replace(orders, /<\/f><v>\d+<\/v>/g, "</f>");
  if (kind === "number") {
    replace(orders, '<c r="B1"><v>5', '<c r="B1"><v>8');
  } else {
    replace(catalog, '<c r="F9" t="s"><v>3', '<c r="F9" t="s"><v>2');
    replace("xl/sharedStrings.xml", 'uniqueCount="4"', 'uniqueCount="3"');
    replace("xl/sharedStrings.xml", "<si><t>W&#97;ter</t></si>", "");
  }
  const actual = unzipSync(result);
  assert.deepEqual(Object.keys(actual).sort(), Object.keys(expected).sort());
  for (const [path, bytes] of Object.entries(expected))
    assert.deepEqual(actual[path], bytes, path);
}

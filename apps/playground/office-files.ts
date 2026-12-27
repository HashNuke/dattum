import assert from "node:assert/strict";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";

/** Add one unknown attribute beside the omitted metrics. All cell values
 * and the input's other compatibility decisions should be unchanged. */
export function mixedMetadata(input: Uint8Array) {
  const sheet = "xl/worksheets/sheet1.xml";
  const files = unzipSync(input);
  const xml = strFromU8(files[sheet]);
  assert(xml.includes('<c r="B1"'));
  files[sheet] = strToU8(xml.replace('<c r="B1"', '<c ac:new="1" r="B1"'));
  return Buffer.from(zipSync(files, { mtime: new Date(2000, 0, 1) }));
}

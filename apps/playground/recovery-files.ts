import { readFileSync } from "node:fs";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";

/** Three interrupted saves derived from the same checked-in Dattam download.
 * Keep the original ZIP as a positive control. Never change a file on disk. */
export function recoveryFiles() {
  const original = readFileSync(
    new URL("../../packages/xlsx/fixtures/edited-output.xlsx", import.meta.url),
  );
  const parts = unzipSync(original);
  const target = "xl/worksheets/sheet1.xml";
  const xml = strFromU8(parts[target]);
  const pack = () =>
    Buffer.from(zipSync(parts, { mtime: new Date(2000, 0, 1) }));
  delete parts[target];
  const missing = pack();
  parts[target] = strToU8(xml.replace(/<\/worksheet>$/, ""));
  return {
    original,
    truncated: original.subarray(0, original.length - 22),
    missing,
    incomplete: pack(),
  };
}

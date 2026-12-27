import { zipSync, type Unzipped, type ZipOptions } from "fflate";
import assert from "node:assert/strict";

/** Force ZIP64 on a small Stock fixture without changing the order, XML or
 * compressed payloads. This builder assumes fflate's simple, comment-free
 * headers. It never handles files supplied to the editor. */
export function zip64Stock(
  parts: Unzipped,
  stock: string,
  options: Pick<ZipOptions, "mtime" | "level">,
) {
  // fflate manages field 1 itself. Reserve space under a temporary field
  // ID, then set the ZIP64 ID after compression and offset calculation.
  const base = zipSync(
    {
      ...parts,
      [stock]: [parts[stock], { extra: { 0x7ffe: new Uint8Array(16) } }],
    },
    options,
  );
  const record = base.length - 22;
  const end = record + 76;
  const bytes = new Uint8Array(end + 22);
  bytes.set(base.subarray(0, record));
  bytes.set(base.subarray(record), end);
  const view = new DataView(bytes.buffer);
  const u16 = (at: number) => view.getUint16(at, true);
  const u32 = (at: number) => view.getUint32(at, true);
  const wide = (at: number, n: number) =>
    view.setBigUint64(at, BigInt(n), true);
  assert.equal(u32(end), 0x06054b50);
  const directory = u32(end + 16);
  let central = directory;
  for (const name of Object.keys(parts)) {
    assert.equal(u32(central), 0x02014b50);
    const extra = central + 46 + u16(central + 28);
    if (name === stock) {
      const local = u32(central + 42);
      const size = u32(central + 24);
      const compressed = u32(central + 20);
      for (const at of [local + 30 + u16(local + 26), extra]) {
        assert.equal(u16(at), 0x7ffe);
        assert.equal(u16(at + 2), 16);
        view.setUint16(at, 1, true);
        wide(at + 4, size);
        wide(at + 12, compressed);
      }
      view.setUint16(local + 4, 45, true);
      view.setUint16(central + 6, 45, true);
      bytes.fill(255, local + 18, local + 26);
      bytes.fill(255, central + 20, central + 28);
    }
    central = extra + u16(central + 30);
  }
  assert.equal(central, record);
  // Version 1 record and locator. Keep the two ordinary disk numbers zero.
  view.setUint32(record, 0x06064b50, true);
  wide(record + 4, 44);
  view.setUint16(record + 12, 45, true);
  view.setUint16(record + 14, 45, true);
  wide(record + 24, u16(end + 8));
  wide(record + 32, u16(end + 10));
  wide(record + 40, u32(end + 12));
  wide(record + 48, directory);
  view.setUint32(record + 56, 0x07064b50, true);
  wide(record + 64, record);
  view.setUint32(record + 72, 1, true);
  bytes.fill(255, end + 8, end + 20);
  return bytes;
}

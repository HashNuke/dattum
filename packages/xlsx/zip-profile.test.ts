import { readFileSync } from "node:fs";
import { expect, it } from "vitest";
import { unzipSync, zipSync, strToU8, strFromU8 } from "fflate";
import { unpack } from "./src/archive.js";
import { decodeXlsx } from "./src/import.js";

const payload = strToU8("Coffee and tea");
function descriptor(prefix: boolean, deflate: boolean) {
  const item = zipSync({ "a.xml": [payload, { level: deflate ? 6 : 0 }] });
  const previous = new DataView(item.buffer);
  const offset = previous.getUint32(item.length - 6, true),
    size = prefix ? 16 : 12;
  const archive = new Uint8Array(item.length + size);
  const view = new DataView(archive.buffer);
  archive.set(item.subarray(0, offset));
  archive.set(item.subarray(offset), offset + size);
  archive.set(item.subarray(14, 26), offset + size - 12);
  if (prefix) view.setUint32(offset, 0x08074b50, true);
  archive.fill(0, 14, 26);
  view.setUint16(6, 8, true);
  view.setUint16(offset + size + 8, 8, true);
  view.setUint32(archive.length - 6, offset + size, true);
  return { archive, offset, size };
}
it.each([
  [false, false],
  [false, true],
  [true, false],
  [true, true],
])(
  "reads an optional descriptor signature (%s) and deflate (%s), checks integrity",
  async (prefix, deflate) => {
    const { archive, offset, size } = descriptor(prefix, deflate);
    expect((await unpack(archive)).get("a.xml")).toEqual(payload);
    archive[offset + size - 1] ^= 1;
    await expect(unpack(archive)).rejects.toMatchObject({ code: "corrupt" });
  },
);
it.each([4, 10, 12])(
  "checks repeated header field at local offset %i",
  async (at) => {
    const file = zipSync({ "a.xml": payload });
    file[at] ^= 1;
    await expect(unpack(file)).rejects.toMatchObject({ code: "corrupt" });
  },
);
it("checks the entire directory header against the OPC field budget", async () => {
  const sample = (n: number) =>
    zipSync({ "a.xml": [payload, { comment: "x".repeat(n) }] });
  const limit = 65535 - 46 - 5;
  expect((await unpack(sample(limit))).size).toBe(1);
  await expect(unpack(sample(limit + 1))).rejects.toMatchObject({
    code: "corrupt",
  });
});
it("recognizes split logical items as unsupported independently of normal ZIP compression", async () => {
  const parts = unzipSync(
    new Uint8Array(
      readFileSync(new URL("./fixtures/dialect-strict.xlsx", import.meta.url)),
    ),
  );
  const name = "[Content_Types].xml";
  const xml = strFromU8(parts[name]);
  delete parts[name];
  parts[name + "/[0].piece"] = strToU8(xml.slice(0, 92));
  parts[name + "/[1].last.piece"] = strToU8(xml.slice(92));
  await expect(decodeXlsx(zipSync(parts))).rejects.toMatchObject({
    code: "unsupported",
  });
});
it("reads ordinary items with local extra fields and growth padding", async () => {
  const growth = new Uint8Array([0x28, 0xa0, 2, 0, 0, 0]);
  const file = zipSync({ a: [payload, { extra: { [0xa220]: growth } }] });
  expect((await unpack(file)).get("a")).toEqual(payload);
});

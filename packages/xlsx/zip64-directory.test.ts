import { readFileSync } from "node:fs";
import { expect, it } from "vitest";
import { strToU8, zipSync } from "fflate";
import { makeInventory } from "./src/inventory.js";
import { unpack } from "./src/archive.js";
import { decodeXlsx } from "./src/import.js";

const fixture = (name: string) =>
  new Uint8Array(
    readFileSync(new URL("./fixtures/" + name + ".xlsx", import.meta.url)),
  );
for (const mode of ["Always", "AlwaysWithCompatibility", "AsNeeded"]) {
  it.each(["seek", "stream"])(
    "reads Apache Commons Compress " + mode + " (%s)",
    async (delivery) => {
      const bytes = fixture("zip64/" + mode + "-" + delivery);
      const plain = fixture("dialect-transitional");
      expect(await unpack(bytes)).toEqual(await unpack(plain));
      expect(await decodeXlsx(bytes)).toEqual(await decodeXlsx(plain));
    },
  );
}

const data = strToU8("Coffee and tea");
// Use ordinary, unchanged member headers so that a V1 footer can be tested
// independently of local and central extensions.
function fixtureEnd(mask = 63, comment = 0) {
  const source = zipSync({ a: data }, { mtime: new Date(2000, 0, 1) });
  const bytes = new Uint8Array(source.length + 76 + comment);
  const record = source.length - 22,
    locator = record + 56,
    end = record + 76;
  bytes.set(source.subarray(0, record));
  bytes.set(source.subarray(record), end);
  const view = new DataView(bytes.buffer);
  const dir = view.getUint32(end + 16, true);
  view.setUint32(record, 0x06064b50, true);
  view.setBigUint64(record + 4, 44n, true);
  view.setUint16(record + 12, 45, true);
  view.setUint16(record + 14, 45, true);
  view.setBigUint64(record + 24, 1n, true);
  view.setBigUint64(record + 32, 1n, true);
  view.setBigUint64(record + 40, BigInt(record - dir), true);
  view.setBigUint64(record + 48, BigInt(dir), true);
  view.setUint32(locator, 0x07064b50, true);
  view.setBigUint64(locator + 8, BigInt(record), true);
  view.setUint32(locator + 16, 1, true);
  view.setUint16(end + 20, comment, true);
  for (const [index, offset] of [4, 6, 8, 10, 12, 16].entries()) {
    if (mask & (1 << index))
      bytes.fill(255, end + offset, end + offset + (offset < 12 ? 2 : 4));
  }
  return { bytes, view, record, locator, end, dir };
}
it("accepts a V1 end record with any mix of actual and sentinel fields", async () => {
  for (let mask = 0; mask < 64; mask++) {
    const { bytes } = fixtureEnd(mask);
    expect((await unpack(bytes)).get("a")).toEqual(data);
  }
});
it.each([4, 6, 8, 10, 12, 16])(
  "cross-checks ordinary end field %i against V1",
  async (offset) => {
    const { bytes, end } = fixtureEnd(0);
    bytes[end + offset] ^= 1;
    await expect(unpack(bytes)).rejects.toMatchObject({ code: "corrupt" });
  },
);
it("handles an archive comment at the limit even when it contains another end marker", async () => {
  const { bytes, view, end } = fixtureEnd(63, 65535);
  view.setUint32(end + 22, 0x06054b50, true);
  view.setUint16(end + 22 + 20, 65535 - 22, true);
  expect((await unpack(bytes)).get("a")).toEqual(data);
});
it("refuses ambiguous directory geometry including a V1 candidate", async () => {
  const { bytes, view, end, dir } = fixtureEnd(63, 47 + 22);
  const other = end + 22;
  bytes.copyWithin(other, dir, dir + 47);
  bytes.copyWithin(other + 47, end, end + 22);
  view.setUint16(other + 47 + 20, 0, true);
  view.setUint32(other + 47 + 4, 0, true);
  view.setUint32(other + 47 + 8, 0x00010001, true);
  view.setUint32(other + 47 + 12, 47, true);
  view.setUint32(other + 47 + 16, other, true);
  await expect(unpack(bytes)).rejects.toMatchObject({ code: "conflict" });
});
it.each([
  ["record signature", 0, "corrupt"],
  ["too short", 4, "corrupt"],
  ["disk number", 16, "unsupported"],
  ["directory disk", 20, "unsupported"],
  ["count mismatch", 24, "corrupt"],
  ["high count word", 36, "corrupt"],
  ["directory size", 40, "corrupt"],
  ["directory offset", 48, "corrupt"],
  ["locator disk", 60, "unsupported"],
  ["locator offset", 64, "corrupt"],
  ["high offset word", 68, "corrupt"],
  ["split archive", 72, "unsupported"],
] as const)("checks %s in the ZIP64 end records", async (_, offset, code) => {
  const { bytes, record } = fixtureEnd();
  if (offset === 4) bytes[record + 4] = 43;
  else if (offset === 72) bytes[record + 72] = 2;
  else bytes[record + offset] ^= 1;
  await expect(unpack(bytes)).rejects.toMatchObject({ code });
});
it("declines the separate version 2 layout and extensible records", async () => {
  for (const version of [45, 62]) {
    const { bytes, view, record } = fixtureEnd();
    view.setUint16(record + 14, version, true);
    if (version === 45) view.setBigUint64(record + 4, 45n, true);
    await expect(unpack(bytes)).rejects.toMatchObject({ code: "unsupported" });
  }
});
it.each([4097n, 65535n, 2n ** 53n + 1n])(
  "enforces the entry count policy before narrowing %s",
  async (count) => {
    const { bytes, view, record } = fixtureEnd();
    view.setBigUint64(record + 24, count, true);
    view.setBigUint64(record + 32, count, true);
    await expect(unpack(bytes)).rejects.toMatchObject({ code: "limit" });
  },
);
it("treats a literal 65535 ZIP32 count as above the application limit", async () => {
  const bytes = zipSync({ a: data }, { mtime: new Date(2000, 0, 1) });
  bytes.fill(255, bytes.length - 14, bytes.length - 10);
  await expect(unpack(bytes)).rejects.toMatchObject({ code: "limit" });
});

it("distinguishes directory-only ZIP64 from member extensions", async () => {
  const report = await makeInventory(fixtureEnd(0).bytes);
  expect(report.status).toBe("partial");
  expect(report.zip64).toEqual({ directory: true, entries: 0 });
});

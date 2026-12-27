import { expect, it } from "vitest";
import { unpack } from "./src/archive.js";

const end = 0xfffffffe,
  free = 0xffffffff;
const signature = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];

/** Directory-only test container. It holds no protected stream contents. */
function compound(names: string[], version = 3) {
  const sector = version === 3 ? 512 : 4096;
  const bytes = new Uint8Array(sector * 4);
  const view = new DataView(bytes.buffer);
  const u16 = (at: number, n: number) => view.setUint16(at, n, true);
  const u32 = (at: number, n: number) => view.setUint32(at, n, true);
  bytes.set(signature);
  u16(24, 62);
  u16(26, version);
  u16(28, 65534);
  u16(30, version === 3 ? 9 : 12);
  u16(32, 6);
  u32(40, version === 3 ? 0 : 2);
  u32(44, 1);
  u32(48, 1);
  u32(56, 4096);
  u32(60, end);
  u32(68, end);
  bytes.fill(255, 76, 512);
  u32(76, 0);
  bytes.fill(255, sector, 2 * sector);
  u32(sector, 0xfffffffd);
  u32(sector + 4, 2);
  u32(sector + 8, end);
  const offset = (id: number) => 2 * sector + id * 128;
  const last = sector / 128;
  function item(id: number, name: string, child = free, right = free) {
    const at = offset(id);
    Array.from(name).forEach((ch, i) => u16(at + i * 2, ch.charCodeAt(0)));
    u16(at + 64, name.length * 2 + 2);
    bytes[at + 66] = id ? 2 : 5;
    bytes[at + 67] = 1;
    u32(at + 68, free);
    u32(at + 72, right);
    u32(at + 76, child);
    u32(at + 116, end);
  }
  item(0, "Root Entry", names.length ? 1 : free);
  if (names[0]) item(1, names[0], free, names.length > 1 ? last : free);
  if (names[1]) item(last, names[1]);
  return { bytes, u32, sector, offset, last };
}
it.each([3, 4])(
  "identifies an encrypted package only from both top-level streams in a v%i directory",
  async (version) => {
    const { bytes } = compound(["EncryptionInfo", "EncryptedPackage"], version);
    // An unrelated marker must not misclassify the outer container.
    bytes.set([80, 75, 5, 6], bytes.length - 22);
    await expect(unpack(bytes)).rejects.toMatchObject({ code: "protected" });
  },
);
it.each([
  ["Workbook"],
  ["EncryptedPackage"],
  ["EncryptionInfo"],
  ["EncryptionInfo", "NotThePackage"],
])(
  "classifies other compound containers as unsupported (%s)",
  async (...names) => {
    await expect(unpack(compound(names).bytes)).rejects.toMatchObject({
      code: "unsupported",
    });
  },
);
it("does not classify a detached directory entry as protection", async () => {
  const { bytes, u32, offset } = compound([
    "EncryptionInfo",
    "EncryptedPackage",
  ]);
  u32(offset(1) + 72, free);
  await expect(unpack(bytes)).rejects.toMatchObject({ code: "unsupported" });
});
it("recognizes neither truncated nor cyclical directory metadata as positive evidence", async () => {
  for (const bad of ["truncated", "FAT", "sibling", "outside", "signature"]) {
    const { bytes, u32, sector, offset, last } = compound([
      "EncryptionInfo",
      "EncryptedPackage",
    ]);
    if (bad === "FAT") u32(sector + 8, 1);
    if (bad === "sibling") u32(offset(last) + 68, 1);
    if (bad === "outside") u32(offset(last) + 72, 999999);
    if (bad === "signature") bytes[30] = 11;
    await expect(
      unpack(bad === "truncated" ? bytes.slice(0, 32) : bytes),
      bad,
    ).rejects.toMatchObject({ code: "corrupt" });
  }
});

it("ignores streams nested under a separate storage and honors typed-array offsets", async () => {
  const { bytes, offset, u32, last } = compound([
    "EncryptionInfo",
    "EncryptedPackage",
  ]);
  const outside = new Uint8Array(bytes.length + 12);
  outside.set(bytes, 5);
  await expect(
    unpack(outside.subarray(5, 5 + bytes.length)),
  ).rejects.toMatchObject({ code: "protected" });
  bytes[offset(1) + 66] = 1;
  u32(offset(1) + 72, free);
  u32(offset(1) + 76, last);
  await expect(unpack(bytes)).rejects.toMatchObject({ code: "unsupported" });
});

it("follows an additional FAT index sector and refuses an allocation loop", async () => {
  const { bytes, sector } = compound(["EncryptionInfo", "EncryptedPackage"]);
  const far = 109 * 128;
  const sample = new Uint8Array((far + 2) * sector);
  sample.set(bytes.subarray(0, sector));
  const view = new DataView(sample.buffer);
  const write = (a: number, n: number) => view.setUint32(a, n, true);
  sample.fill(255, sector, 112 * sector);
  write(44, 110);
  write(68, 110);
  write(72, 1);
  for (let i = 0; i < 110; i++) {
    write(i < 109 ? 76 + i * 4 : 111 * sector, i);
    write(sector + i * 4, 0xfffffffd);
  }
  write(sector + 110 * 4, 0xfffffffc);
  write(112 * sector - 4, end);
  write(48, 111);
  write(sector + 111 * 4, far);
  write(sector + far * 4, end);
  sample.set(bytes.slice(2 * sector, 3 * sector), 112 * sector);
  sample.set(bytes.slice(3 * sector), (far + 1) * sector);
  await expect(unpack(sample)).rejects.toMatchObject({ code: "protected" });
  write(112 * sector - 4, 110);
  await expect(unpack(sample)).rejects.toMatchObject({ code: "corrupt" });
});

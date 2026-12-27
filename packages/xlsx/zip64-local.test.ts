import { readFileSync } from "node:fs";
import { expect, it } from "vitest";
import { strToU8, zipSync } from "fflate";
import { inputFailure } from "./src/input-issue.js";
import { unpack } from "./src/archive.js";
import { decodeXlsx } from "./src/import.js";

const fixture = (name: string) =>
  new Uint8Array(
    readFileSync(new URL("./fixtures/" + name + ".xlsx", import.meta.url)),
  );
it.each(["seek", "stream"])(
  "reads a small ZIP64 member from Python zipfile (%s)",
  async (mode) => {
    const bytes = fixture("zip64/python-" + mode);
    const plain = fixture("dialect-strict");
    const original = bytes.slice();
    expect(await unpack(bytes)).toEqual(await unpack(plain));
    expect(await decodeXlsx(bytes)).toEqual(await decodeXlsx(plain));
    expect(bytes).toEqual(original);
  },
);

// Build the local extension independently. Leave the directory and all
// other entry fields in ZIP32 form. The file name is a single ASCII byte.
const text = strToU8("Coffee and tea");
function local(mode: "plain" | "signed" | "unsigned", deflate = false) {
  const base = zipSync(
    { a: [text, { level: deflate ? 6 : 0 }] },
    { mtime: new Date(2000, 0, 1) },
  );
  const original = new DataView(base.buffer);
  const directory = original.getUint32(base.length - 6, true);
  const size = original.getUint32(22, true),
    length = original.getUint32(18, true);
  const extra = Uint8Array.of(
    0x20,
    0xa2,
    2,
    0,
    0,
    0,
    1,
    0,
    16,
    0,
    ...Array(16).fill(0),
  );
  const tail = mode === "signed" ? 24 : mode === "unsigned" ? 20 : 0;
  const bytes = new Uint8Array(base.length + extra.length + tail);
  const view = new DataView(bytes.buffer);
  const data = 31 + extra.length,
    after = directory + extra.length,
    central = after + tail;
  bytes.set(base.subarray(0, 31));
  bytes.set(extra, 31);
  bytes.set(base.subarray(31, directory), data);
  bytes.set(base.subarray(directory), central);
  view.setUint16(4, 45, true);
  view.setUint16(central + 6, 45, true);
  view.setUint16(28, extra.length, true);
  view.setUint32(bytes.length - 6, central, true);
  bytes.fill(255, 18, 26);
  if (tail) {
    view.setUint16(6, 8, true);
    view.setUint16(central + 8, 8, true);
    view.setUint32(14, 0, true);
    if (mode === "signed") view.setUint32(after, 0x08074b50, true);
    view.setUint32(central - 20, original.getUint32(14, true), true);
    view.setUint32(central - 16, length, true);
    view.setUint32(central - 8, size, true);
  } else {
    view.setUint32(data - 16, size, true);
    view.setUint32(data - 8, length, true);
  }
  return { bytes, view, central, data };
}
for (const mode of ["plain", "signed", "unsigned"] as const) {
  it.each([true, false])(
    "reads " + mode + " local extended sizes, DEFLATE %s",
    async (deflate) => {
      const { bytes } = local(mode, deflate);
      expect((await unpack(bytes)).get("a")).toEqual(text);
    },
  );
}
it.each(["signed", "unsigned"] as const)(
  "checks all size bytes of a %s descriptor",
  async (mode) => {
    for (const offset of [1, 9, 16, 20]) {
      const { bytes, central } = local(mode, true);
      bytes[central - offset] ^= 1;
      await expect(unpack(bytes)).rejects.toMatchObject({ code: "corrupt" });
    }
  },
);
it.each(["plain", "signed"] as const)(
  "rejects an inconsistent %s local extension",
  async (mode) => {
    for (const bad of [
      "duplicate",
      "short",
      "high word",
      "one marker",
      "wrong size",
      "short prefix",
    ]) {
      const { bytes, view, data } = local(mode, true);
      if (bad === "duplicate") view.setUint16(31, 1, true);
      if (bad === "short") view.setUint16(data - 18, 15, true);
      if (bad === "high word") view.setUint32(data - 4, 0x200000, true);
      if (bad === "one marker") view.setUint32(22, text.length, true);
      if (bad === "wrong size") view.setUint32(data - 16, 99, true);
      if (bad === "short prefix") view.setUint16(33, 100, true);
      await expect(unpack(bytes), bad).rejects.toMatchObject({
        code: "corrupt",
      });
    }
  },
);
it("allows a local version 45 when only the local header carries extended sizes", async () => {
  const { bytes, central, view } = local("plain");
  view.setUint16(central + 6, 20, true);
  expect((await unpack(bytes)).get("a")).toEqual(text);
  view.setUint16(4, 20, true);
  await expect(unpack(bytes)).rejects.toMatchObject({ code: "unsupported" });
});

it("reports an unsupported layout without dismissing every ZIP64 workbook", async () => {
  const { bytes } = local("plain");
  const end = bytes.length - 22;
  new DataView(bytes.buffer).setUint32(end + 16, 0xffffffff, true);
  await expect(unpack(bytes).catch(inputFailure)).resolves.toEqual({
    code: "unsupported",
    error: "Unsupported ZIP64 layout",
  });
});

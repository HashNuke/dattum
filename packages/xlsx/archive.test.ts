import { readFileSync } from "node:fs";
import { expect, it } from "vitest";
import { unpack } from "./src/archive.js";
const fixture = (name: string) =>
  new Uint8Array(
    readFileSync(new URL("./fixtures/" + name + ".xlsx", import.meta.url)),
  );
it.each(["stock", "calc"])(
  "reads %s with independently generated ZIP headers",
  async (name) => {
    const files = await unpack(fixture(name));
    expect(files.has("xl/workbook.xml")).toBe(true);
  },
);
it("rejects malformed, truncated and inconsistent headers and oversized input", async () => {
  const original = fixture("stock");
  for (const bytes of [
    new Uint8Array(),
    original.slice(0, -1),
    new Uint8Array(32 * 1024 * 1024 + 1),
  ])
    await expect(unpack(bytes)).rejects.toThrow();
  for (const offset of [6, 8, 14, 18, 22, 30, 50]) {
    const bytes = original.slice();
    bytes[offset] ^= 1;
    await expect(unpack(bytes)).rejects.toThrow();
  }
});
import { zipSync, strToU8 } from "fflate";
it("checks actual output against the claimed budget and rejects unsafe paths", async () => {
  const bytes = zipSync({ "data.xml": strToU8("hello world".repeat(80)) });
  const header = bytes.findIndex(
    (b, i) =>
      b === 80 &&
      bytes[i + 1] === 75 &&
      bytes[i + 2] === 1 &&
      bytes[i + 3] === 2,
  );
  const view = new DataView(bytes.buffer);
  view.setUint32(22, 4, true);
  view.setUint32(header + 24, 4, true);
  await expect(unpack(bytes)).rejects.toThrow(/exceeds/);
  await expect(unpack(zipSync({ "../a": new Uint8Array() }))).rejects.toThrow(
    /path/,
  );
  await expect(
    unpack(zipSync({ huge: new Uint8Array(2 ** 20) })),
  ).rejects.toThrow(/expansion/);
});
it("rejects ambiguous package paths and truncated descriptors", async () => {
  await expect(
    unpack(zipSync({ "A.xml": new Uint8Array(), "a.xml": new Uint8Array() })),
  ).rejects.toThrow(/duplicate/);
  const bytes = fixture("calc");
  const view = new DataView(bytes.buffer);
  const directory = view.getUint32(bytes.length - 6, true);
  view.setUint32(directory + 20, bytes.length, true);
  await expect(unpack(bytes)).rejects.toThrow(/ZIP bounds/);
});

it("keeps Unicode part names distinct when only their non-ASCII letters differ", async () => {
  const parts = await unpack(
    zipSync({ "É.xml": new Uint8Array(), "é.xml": new Uint8Array() }),
  );
  expect([...parts.keys()]).toEqual(["É.xml", "é.xml"]);
});

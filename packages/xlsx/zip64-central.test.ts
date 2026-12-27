import { expect, it, vi } from "vitest";
import { strToU8, zipSync } from "fflate";
import { makeInventory } from "./src/inventory.js";
import { unpack } from "./src/archive.js";

const payload = strToU8("Coffee and tea".repeat(12));
// Keep an ordinary first file. The second member has a nonzero offset,
// different stored and expanded lengths, and an ordinary local header.
// Each bit selects a central sentinel in APPNOTE 6.2.0 field order.
function sample(mask: number, redundantDisk = false) {
  const original = zipSync(
    { a: payload, b: payload },
    { mtime: new Date(2000, 0, 1) },
  );
  const old = new DataView(original.buffer);
  const end = original.length - 22;
  const header = old.getUint32(end + 16, true) + 47;
  const fields = [24, 20, 42, 34].filter((_, i) => mask & (1 << i));
  const n =
    fields.reduce((count, key) => count + (key === 34 ? 4 : 8), 0) +
    (redundantDisk ? 4 : 0);
  const extra = 4 + n + 4;
  const bytes = new Uint8Array(original.length + extra);
  const view = new DataView(bytes.buffer);
  bytes.set(original.subarray(0, end));
  bytes.set(original.subarray(end), end + extra);
  view.setUint32(end + extra + 12, 94 + extra, true);
  view.setUint16(header + 6, 45, true);
  view.setUint16(header + 30, extra, true);
  view.setUint16(end, 1, true);
  view.setUint16(end + 2, n, true);
  let at = end + 4;
  for (const key of fields) {
    if (key === 34) {
      view.setUint16(header + key, 0xffff, true);
      at += 4;
    } else {
      view.setUint32(header + key, 0xffffffff, true);
      view.setUint32(at, old.getUint32(header + key, true), true);
      at += 8;
    }
  }
  // Unrelated zero-length field after the ZIP64 extension.
  view.setUint16(end + 4 + n, 0xa220, true);
  return { bytes, view, at: end + 4, header };
}
it.each(Array.from({ length: 15 }, (_, i) => i + 1))(
  "reads exactly the required central fields for sentinel mask %i",
  async (mask) => {
    const { bytes } = sample(mask);
    const result = await unpack(bytes);
    expect([...result]).toEqual([
      ["a", payload],
      ["b", payload],
    ]);
  },
);
it("accepts only a matching optional disk zero after the three Apache Always fields", async () => {
  const { bytes, view, at } = sample(7, true);
  expect((await unpack(bytes)).get("b")).toEqual(payload);
  view.setUint32(at + 24, 1, true);
  await expect(unpack(bytes)).rejects.toMatchObject({ code: "corrupt" });
  await expect(unpack(sample(3, true).bytes)).rejects.toMatchObject({
    code: "corrupt",
  });
});
it("uses the central disk start value and rejects split members", async () => {
  const { bytes, view, at } = sample(8);
  view.setUint32(at, 1, true);
  await expect(unpack(bytes)).rejects.toMatchObject({ code: "unsupported" });
});
it.each([1n << 32n, (1n << 53n) + 1n, (1n << 64n) - 1n])(
  "checks wide limits before allocating or inflating (%s)",
  async (high) => {
    const Original = DecompressionStream;
    const spy = vi.fn(function (this: object, kind: CompressionFormat) {
      return new Original(kind);
    });
    vi.stubGlobal("DecompressionStream", spy);
    try {
      for (const field of [1, 2, 4]) {
        const { bytes, view, at } = sample(field);
        view.setBigUint64(
          at,
          high === 1n << 32n ? high + BigInt(view.getUint32(at, true)) : high,
          true,
        );
        await expect(unpack(bytes)).rejects.toMatchObject({
          code: field === 4 ? "corrupt" : "limit",
        });
      }
      expect(spy).not.toHaveBeenCalled();
    } finally {
      vi.unstubAllGlobals();
    }
  },
);
it.each([
  "duplicate",
  "truncated",
  "reordered",
  "ordinary mismatch",
  "unknown prefix",
  "version",
])("validates the full central extension before decoding (%s)", async (bad) => {
  const { bytes, view, at, header } = sample(7);
  if (bad === "duplicate") view.setUint16(at + 24, 1, true);
  if (bad === "truncated") view.setUint16(at - 2, 23, true);
  if (bad === "reordered") {
    const value = view.getBigUint64(at, true);
    view.setBigUint64(at, view.getBigUint64(at + 8, true), true);
    view.setBigUint64(at + 8, value, true);
  }
  if (bad === "ordinary mismatch") view.setUint32(at, payload.length + 1, true);
  if (bad === "unknown prefix") view.setUint16(at - 4, 9, true);
  if (bad === "version") view.setUint16(header + 6, 20, true);
  await expect(unpack(bytes)).rejects.toMatchObject({
    code: bad === "version" ? "unsupported" : "corrupt",
  });
});

it("counts a central-only ZIP64 extension on a partial inventory", async () => {
  const report = await makeInventory(sample(4).bytes);
  expect(report.status).toBe("partial");
  expect(report.zip64).toEqual({ directory: false, entries: 1 });
});

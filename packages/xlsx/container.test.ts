import { expect, it, vi } from "vitest";
import { strToU8, zipSync } from "fflate";
import { unpack } from "./src/archive.js";

function sample() {
  const bytes = zipSync({
    "a.xml": strToU8("Coffee".repeat(80)),
    b: new Uint8Array(),
  });
  const view = new DataView(bytes.buffer);
  const end = bytes.length - 22;
  const dir = view.getUint32(end + 16, true);
  const last = dir + 46 + 5;
  expect(view.getUint32(last, true)).toBe(0x02014b50);
  return { bytes, view, end, dir, last };
}

it("checks all headers and offsets before starting the first inflater", async () => {
  const Original = DecompressionStream,
    spy = vi.fn(function (this: object, kind: CompressionFormat) {
      return new Original(kind);
    });
  vi.stubGlobal("DecompressionStream", spy);
  try {
    const { bytes, view, last } = sample();
    view.setUint16(last + 10, 12, true);
    view.setUint16(view.getUint32(last + 42, true) + 8, 12, true);
    await expect(unpack(bytes)).rejects.toMatchObject({ code: "unsupported" });
    expect(spy).not.toHaveBeenCalled();
  } finally {
    vi.unstubAllGlobals();
  }
});
it.each([5, 22, 64, 65535])(
  "accepts a bounded archive comment of %i bytes including a fake end marker",
  async (length) => {
    const { bytes, view, end } = sample();
    view.setUint16(end + 20, length, true);
    const archive = new Uint8Array(bytes.length + length);
    archive.set(bytes);
    archive.set([80, 75, 5, 6], bytes.length);
    const sizes = new Map<string, number>();
    const parts = await unpack(archive, sizes);
    expect(parts.get("a.xml")?.length).toBe(480);
    expect(parts.get("b")?.length).toBe(0);
    expect(sizes.get("a.xml")).toBe(view.getUint32(18, true));
    expect(sizes.get("b")).toBe(
      view.getUint32(view.getUint32(end + 16, true) + 51 + 20, true),
    );
  },
);
it.each([
  ["unsupported", "split", ({ view, end }) => view.setUint16(end + 4, 1, true)],
  [
    "unsupported",
    "split member",
    ({ view, dir }) => view.setUint16(dir + 34, 8, true),
  ],
  [
    "unsupported",
    "ZIP64 directory",
    ({ view, end }) => view.setUint32(end + 16, 0xffffffff, true),
  ],
  [
    "unsupported",
    "ZIP64 count",
    ({ view, end }) => view.setUint16(end + 10, 65535, true),
  ],
  [
    "unsupported",
    "ZIP64 member",
    ({ view, dir }) => view.setUint32(dir + 24, 0xffffffff, true),
  ],
  [
    "limit",
    "entry count",
    ({ view, end }) => {
      view.setUint16(end + 8, 4097, true);
      view.setUint16(end + 10, 4097, true);
    },
  ],
  [
    "protected",
    "encrypted member",
    ({ view, dir }) => {
      view.setUint16(dir + 8, 1, true);
      view.setUint16(6, 1, true);
    },
  ],
  [
    "corrupt",
    "conflicting flags",
    ({ view, dir }) => view.setUint16(dir + 8, 1, true),
  ],
  [
    "corrupt",
    "truncated",
    ({ view, end }) => view.setUint16(end + 20, 7, true),
  ],
  [
    "corrupt",
    "CRC difference",
    ({ view, dir }) => {
      view.setUint32(dir + 16, 1234, true);
      view.setUint32(14, 1234, true);
    },
  ],
] satisfies [string, string, (s: ReturnType<typeof sample>) => void][])(
  "classifies %s evidence for %s",
  async (code, _, edit) => {
    const parts = sample();
    edit(parts);
    await expect(unpack(parts.bytes)).rejects.toMatchObject({ code });
  },
);
it("distinguishes a case-equivalent duplicate from damage", async () => {
  await expect(
    unpack(
      zipSync({
        "Report.xml": new Uint8Array(),
        "report.xml": new Uint8Array(),
      }),
    ),
  ).rejects.toMatchObject({ code: "conflict" });
});

it("does not mistake a ZIP64 locator signature in an ordinary item comment for another archive format", async () => {
  const bytes = zipSync({
    a: [new Uint8Array(), { comment: "PK\u0006\u0007abcdefghijklmnop" }],
  });
  const view = new DataView(bytes.buffer);
  expect(view.getUint32(bytes.length - 42, true)).toBe(0x07064b50);
  expect((await unpack(bytes)).has("a")).toBe(true);
});

it.each([0, 8])(
  "reports local ZIP64 size markers even with ZIP32 directory values and flags %i",
  async (flags) => {
    const { bytes, view, dir } = sample();
    view.setUint16(6, flags, true);
    view.setUint16(dir + 8, flags, true);
    view.setUint32(18, 0xffffffff, true);
    view.setUint32(22, 0xffffffff, true);
    await expect(unpack(bytes)).rejects.toMatchObject({ code: "unsupported" });
  },
);

it("checks stored lengths in the directory pass before inflating other parts", async () => {
  const Original = DecompressionStream;
  const spy = vi.fn(function (this: object, kind: CompressionFormat) {
    return new Original(kind);
  });
  const bytes = zipSync({
    "a.xml": strToU8("Coffee".repeat(80)),
    b: [strToU8("abc"), { level: 0 }],
  });
  const view = new DataView(bytes.buffer);
  const last = view.getUint32(bytes.length - 6, true) + 51;
  view.setUint32(last + 24, 4, true);
  view.setUint32(view.getUint32(last + 42, true) + 22, 4, true);
  vi.stubGlobal("DecompressionStream", spy);
  try {
    await expect(unpack(bytes)).rejects.toMatchObject({ code: "corrupt" });
    expect(spy).not.toHaveBeenCalled();
  } finally {
    vi.unstubAllGlobals();
  }
});

it("classifies the name budget separately from an invalid path", async () => {
  const name = "b".repeat(1024);
  expect((await unpack(zipSync({ [name]: new Uint8Array() }))).has(name)).toBe(
    true,
  );
  await expect(
    unpack(zipSync({ [name + "c"]: new Uint8Array() })),
  ).rejects.toMatchObject({ code: "limit" });
});

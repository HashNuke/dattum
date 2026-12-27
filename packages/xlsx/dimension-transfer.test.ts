import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { readFileSync } from "node:fs";
import { afterEach, expect, it, vi } from "vitest";
import { decodeXlsx } from "./src/import.js";
import { importXlsx } from "./src/index.js";

const bytes = new Uint8Array(
  readFileSync(new URL("./fixtures/dimensions-strict.xlsx", import.meta.url)),
);
afterEach(() => vi.unstubAllGlobals());

async function delivery(input: Uint8Array<ArrayBuffer> = bytes) {
  const original = await decodeXlsx(input);
  let reply: unknown;
  vi.stubGlobal("__DATTUM_WORKER__", "");
  vi.stubGlobal(
    "Worker",
    class {
      onmessage!: (event: { data: unknown }) => void;
      terminate() {}
      postMessage() {
        this.onmessage({
          data: {
            sentAt: performance.timeOrigin + performance.now(),
            result: structuredClone({
              ...original,
              sheetDimensions: reply,
              decodeMs: 1,
            }),
          },
        });
      }
    },
  );
  return {
    reports: original.sheetDimensions,
    receive(value: unknown) {
      reply = value;
      return importXlsx(input.buffer);
    },
  };
}

it("restores only declared metadata as immutable plain values", async () => {
  const { reports, receive } = await delivery();
  const opened = await receive(reports);
  expect(opened.sheetDimensions).toEqual(reports);
  expect(Object.isFrozen(opened.sheetDimensions)).toBe(true);
  for (const entry of opened.sheetDimensions!) {
    expect(Object.isFrozen(entry)).toBe(true);
    expect(Object.isFrozen(entry.declaration)).toBe(true);
    expect(Object.isFrozen(entry.outside)).toBe(true);
  }
  const [a, b] = reports;
  const extra = { raw: "private file text" };
  expect(
    (
      await receive([
        { ...a, ...extra },
        {
          ...b,
          declaration: { ...b.declaration, ...extra },
          outside: { ...b.outside, ...extra },
        },
      ])
    ).sheetDimensions,
  ).toStrictEqual(reports);
  expect((await receive(undefined)).sheetDimensions).toBeUndefined();
});

it("requires a complete ordered list for a native worker report", async () => {
  const {
    reports: [a, b],
    receive,
  } = await delivery();
  for (const bad of [
    null,
    {},
    [],
    [a],
    [a, b, b],
    [b, a],
    [a, a],
    Object.assign(new Array(2), { 0: a }),
    [a, { ...b, sheetId: "absent" }],
  ])
    await expect(receive(bad)).rejects.toMatchObject({ code: "invalid" });
});

it("rejects malformed or contradictory dimension evidence after cloning", async () => {
  const {
    reports: [a, b],
    receive,
  } = await delivery();
  for (const change of [
    { declaration: undefined },
    { declaration: { status: "unknown" } },
    {
      declaration: { status: "invalid", reason: "file text" },
      outside: undefined,
    },
    { declaration: { status: "valid", ref: "XFE2" } },
    { declaration: { status: "valid", ref: "A1:A1" } },
    { declaration: { status: "absent" } },
    { cellRecords: null },
    { cellRecords: null, outside: undefined },
    { cellRecords: "A1", outside: undefined },
    { cellRecords: "A1:Z0" },
    { cellRecords: "F9:A1" },
    { cellRecords: "A1:B3" },
    { outside: undefined },
    { outside: { address: "A1", kind: "content" } },
    { outside: { address: "F9:G9", kind: "content" } },
    { outside: { address: "F9", kind: "blank" } },
    { outside: { address: "B3", kind: "content" } },
    { outside: { address: "F9", kind: "file text" } },
  ]) {
    await expect(receive([a, { ...b, ...change }])).rejects.toMatchObject({
      code: "invalid",
    });
  }
});

it("admits neutral reports and bounded reasons", async () => {
  const {
    reports: [a, b],
    receive,
  } = await delivery();
  for (const change of [
    {
      declaration: { status: "invalid", reason: "misplaced" },
      outside: undefined,
    },
    {
      declaration: { status: "invalid", reason: "malformed" },
      outside: undefined,
    },
    {
      declaration: { status: "invalid", reason: "duplicate" },
      outside: undefined,
    },
    { declaration: { status: "absent" }, outside: undefined },
  ]) {
    const result = await receive([a, { ...b, ...change }]);
    expect(result.sheetDimensions?.[1]).toEqual({ ...b, ...change });
    expect(Object.isFrozen(result.sheetDimensions?.[1].declaration)).toBe(true);
  }
});

it("retains a real outside blank even though the workbook has no value there", async () => {
  const parts = unzipSync(bytes);
  const path = "xl/worksheets/sheet2.xml";
  parts[path] = strToU8(
    strFromU8(parts[path]).replace('<c r="F9" t="s"><v>3</v></c>', ""),
  );
  const { reports, receive } = await delivery(
    zipSync(parts, { mtime: new Date(2000, 0, 1) }),
  );
  const result = await receive(reports);
  expect(result.sheetDimensions?.[1]).toStrictEqual({
    sheetId: "19",
    declaration: { status: "valid", ref: "A1" },
    cellRecords: "A1:B3",
    outside: { address: "B3", kind: "blank" },
  });
  expect(result.workbook.sheets[1].rows).toBe(1);
});

it("keeps an empty sheet and an A1 declaration independent across transfer", async () => {
  const { reports, receive } = await delivery(
    new Uint8Array(
      readFileSync(new URL("./fixtures/typed-calc.xlsx", import.meta.url)),
    ),
  );
  expect((await receive(reports)).sheetDimensions?.[1]).toMatchObject({
    cellRecords: null,
    declaration: { status: "valid", ref: "A1" },
  });
});

it.each([
  { outside: { address: "B3", kind: "blank" } },
  { outside: { address: "D7", kind: "blank" } },
  {
    declaration: { status: "valid", ref: "A1:F9" },
    cellRecords: "G10",
    outside: { address: "G10", kind: "blank" },
  },
  {
    declaration: { status: "valid", ref: "A1:F9" },
    cellRecords: "A10:F10",
    outside: { address: "A10", kind: "blank" },
  },
  {
    declaration: { status: "valid", ref: "A1:F9" },
    cellRecords: "G1:G9",
    outside: { address: "G1", kind: "blank" },
  },
])(
  "rejects evidence that contradicts the populated extent %j",
  async (change) => {
    const {
      reports: [a, b],
      receive,
    } = await delivery();
    await expect(receive([a, { ...b, ...change }])).rejects.toMatchObject({
      code: "invalid",
    });
  },
);

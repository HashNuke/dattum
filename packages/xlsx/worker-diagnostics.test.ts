import { readFileSync } from "node:fs";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { it, expect, vi } from "vitest";

const source = new Uint8Array(
  readFileSync(new URL("./fixtures/dialect-strict.xlsx", import.meta.url)),
);
it("keeps labels, links and arbitrary XML diagnostics out of worker errors", async () => {
  const stub = {
    postMessage: vi.fn(),
    onmessage: undefined as
      undefined | ((event: { data: unknown }) => Promise<void>),
  };
  vi.stubGlobal("self", stub);
  try {
    await import("./src/worker.js");
    const canary = "private.probe.invalid";
    for (const [name, from, to, code] of [
      ["_rels/.rels", "<Relationships ", "<" + canary + " ", "corrupt"],
      [
        "_rels/.rels",
        "<Relationship ",
        "<" + canary + ' note="x" ',
        "unsupported",
      ],
      ["xl/workbook.xml", "<sheets>", "<" + canary + ":sheets>", "corrupt"],
      [
        "xl/workbook.xml",
        'conformance="strict"',
        'conformance="transitional"',
        "conflict",
      ],
    ]) {
      const parts = unzipSync(source);
      const xml = strFromU8(parts[name]);
      expect(xml).toContain(from);
      parts[name] = strToU8(xml.replace(from, to));
      await stub.onmessage!({ data: { bytes: zipSync(parts).buffer } });
      const message = stub.postMessage.mock.lastCall![0];
      expect(message.code).toBe(code);
      expect(message.error).toEqual(expect.any(String));
      expect(message.error).not.toContain(canary);
    }
    for (const [flags, code] of [
      [1, "protected"],
      [16, "unsupported"],
    ] as const) {
      const data = source.slice();
      const view = new DataView(data.buffer);
      view.setUint16(6, flags, true);
      view.setUint16(view.getUint32(data.length - 6, true) + 8, flags, true);
      await stub.onmessage!({ data: { bytes: data.buffer } });
      expect(stub.postMessage.mock.lastCall![0]).toMatchObject({ code });
    }
  } finally {
    vi.unstubAllGlobals();
  }
});

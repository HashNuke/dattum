import { expect, it, vi } from "vitest";
import { createWorkbook } from "@dattum/core";
import { encodeXlsx } from "./src/export.js";

// Keep the real XML and UTF-8 conversion. Pad the reported size of this tiny
// worksheet to the allowed maximum without allocating a 96 MiB fixture.
const size = vi.hoisted(() => ({ padding: 0, bytes: 0 }));
vi.mock("fflate", async (load) => {
  const codec = await load<typeof import("fflate")>();
  return {
    ...codec,
    strToU8(xml: string) {
      const bytes = codec.strToU8(xml);
      if (!xml.startsWith("<worksheet ")) return bytes;
      size.bytes = bytes.length;
      return { length: size.bytes + size.padding };
    },
    zipSync: () => new Uint8Array(0),
  };
});

it("includes the dimension tag in the expanded worksheet limit", () => {
  const book = createWorkbook([
    { id: "s", name: "Test", cells: [{ row: 0, column: 0, value: "東京" }] },
  ]);
  const file = (includeSheetDimensions: boolean) =>
    encodeXlsx(book, "data-only", undefined, "strict", undefined, {
      includeSheetDimensions,
    });
  file(false);
  size.padding = 96 * 1024 * 1024 - size.bytes;
  expect(() => file(false)).not.toThrow();
  expect(() => file(true)).toThrow(/Expanded workbook exceeds size limit/);
});

import { createHash } from "node:crypto";
import { strFromU8, unzipSync } from "fflate";
import { afterAll, beforeAll, expect, it, vi } from "vitest";
import { encodeXlsx } from "./src/export.js";
import { exportXlsx } from "./src/index.js";
import { salesTable } from "../../apps/playground/src/sales-table.js";
import { tableSample } from "./table-sample.js";
import { writerSample } from "./writer-sample.js";
import { checkWriterDialect } from "./writer-contract.js";
import { installWriterWorker } from "./writer-harness.js";

// Captured at 91b4a94 before changing the codec's editor dependencies.
// Byte controls guard against drift. Check the vocabulary and package
// graph independently. A matching digest alone cannot prove conformance.
const archives = [
  [
    "ordinary",
    "data-only",
    undefined,
    "0fa2e32e1bea1ccac5c31536c1ba6713798c18425d74af9f09f2d37c320fdfa0",
    "773c73371ae8a4729b411c55c40e68c366debf8541020eef22e7b9694b06d15a",
  ],
  [
    "ordinary",
    "data-only",
    "two",
    "a09d4d6ae0f8251f66aec3c7b285a9b6c9d254cd076dcc5e3ba50dd71f65e9fc",
    "ea66e15f3c712ab692d66d50dcbff13476353d98624cb729aca615a99ba32525",
  ],
  [
    "ordinary",
    "formatted",
    undefined,
    "4cbc781bf0a0c8bc73de25d60dbec065c0e5f4806909ad21021178a3890684bc",
    "b1db75482d36f89ece1300998d61d337c4a5bebcceb62d30ee4080e4b1095333",
  ],
  [
    "ordinary",
    "formatted",
    "two",
    "fb57b746ad76a7869860a4881c12d10b84875abee9778f11e0e5c1d6e0610223",
    "9dffbcced73cc976f45fabff35ea2d4fdc772be31e21fcc445fb3eab00c2adc9",
  ],
  [
    "table",
    "formatted",
    undefined,
    "fe85aebb8de9a215de2ed7c99f5f819a4c652665ef8d05c02b7ba52f30817e54",
    "7d9f293ce6cc752c54e115cd1d11e3bb852b582dfcf603e5e6d685d7a15a8f9f",
  ],
  [
    "table",
    "formatted",
    "stock",
    "2ec850d60424e8c2aac7ab67bfae29805333470f53fe09ac16cabf83bcfd4add",
    "998608f0a522a0a170a49f32c9eddccb04af6d9d41c6bd3f1c862c11506d1e39",
  ],
  [
    "pivot",
    "formatted",
    undefined,
    "e8146b2370fb6d65dddabb8bda3140780e624dbbe9dc2c89067af659d610ad98",
    "390e73959392314077275e99824e4946440f3f4ddc8c244c8f8799575a93bbd2",
  ],
  [
    "pivot",
    "formatted",
    "summary",
    "8e91f849b027b0ab3219b361bbde22d41a2c4fa7a2e81b7b94d4c25065605c8f",
    "626f720d12aaebbeab7837e53eba65fb9cd5e12254e387641413bd1e14ef10fa",
  ],
] as const;
beforeAll(async () => {
  await installWriterWorker();
});
afterAll(() => vi.unstubAllGlobals());

for (const [kind, mode, activeSheetId, strict, transitional] of archives) {
  it.each(["strict", "transitional"] as const)(
    kind +
      " " +
      mode +
      " %s with " +
      (activeSheetId ?? "default") +
      " tab matches the direct and worker archives",
    async (dialect) => {
      const sales = kind === "pivot" ? salesTable() : undefined;
      const book =
        sales?.editor.getWorkbook() ??
        (kind === "table" ? tableSample() : writerSample(1904));
      const pivot = sales
        ? {
            source: "SalesData",
            sheetId: "summary",
            revision: book.revision,
            definition: sales.getSnapshot().pivot.definition,
          }
        : undefined;
      // ZIP stores local DOS timestamps. Keep this independent of timezone.
      const clock = vi
        .spyOn(Date, "now")
        .mockReturnValue(new Date(2026, 0, 1, 1, 2, 4).getTime());
      try {
        const direct = encodeXlsx(book, mode, pivot, dialect, activeSheetId);
        const choice = { activeSheetId, dialect, blocked: [] };
        const worker = await exportXlsx(
          book,
          mode === "data-only"
            ? { ...choice, mode }
            : { ...choice, mode, source: "new", ...(pivot ? { pivot } : {}) },
        );
        expect(createHash("sha256").update(direct).digest("hex")).toBe(
          dialect === "strict" ? strict : transitional,
        );
        expect(new Uint8Array(worker)).toEqual(direct);
        checkWriterDialect(direct, dialect);
        const meta = strFromU8(unzipSync(direct)["xl/workbook.xml"]);
        if (activeSheetId) expect(meta).toContain('activeTab="1"');
        else expect(meta).not.toContain("activeTab=");
      } finally {
        clock.mockRestore();
        sales?.dispose();
      }
    },
  );
}

import { readFileSync } from "node:fs";
import { expect, it } from "vitest";
import type { SheetVisibility, Workbook } from "@dattum/core";
import { decodeXlsx } from "./src/import.js";
import { encodeXlsx } from "./src/export.js";
import { exportXlsx } from "./src/index.js";
import { preservedXlsx } from "./src/preserve-output.js";
import { preparePreservedXlsx } from "./src/preserve.js";
import { preservedChanges } from "./src/preserve-changes.js";

const original = new Uint8Array(
  readFileSync(new URL("./fixtures/opening-strict.xlsx", import.meta.url)),
);
const { workbook } = await decodeXlsx(original);
function change(
  visibility: SheetVisibility,
  storage: "own" | "prototype" | "non-enumerable" = "own",
): Workbook {
  const [first, other] = workbook.sheets;
  const target = { ...other };
  if (storage === "prototype") Object.setPrototypeOf(target, { visibility });
  else
    Object.defineProperty(target, "visibility", {
      value: visibility,
      enumerable: storage === "own",
    });
  return { ...workbook, sheets: [first, target] };
}

for (const state of ["hidden", "veryHidden", "other", null, false] as const) {
  const book = change(state as SheetVisibility);
  it.each(["data-only", "formatted"] as const)(
    "refuses %s export of " +
      String(state) +
      " even with an empty blocked list",
    async (mode) => {
      const refused = expect.objectContaining({ code: "unsupported" });
      for (const dialect of ["strict", "transitional"] as const) {
        for (const id of [undefined, book.sheets[0].id, book.sheets[1].id]) {
          expect(() => encodeXlsx(book, mode, undefined, dialect, id)).toThrow(
            refused,
          );
          await expect(
            exportXlsx(book, {
              mode,
              source: "new",
              blocked: [],
              dialect,
              activeSheetId: id,
            }),
          ).rejects.toMatchObject({ code: "unsupported" });
        }
      }
    },
  );
  it(
    "refuses a reviewed copy when the live state is " + String(state),
    async () => {
      expect(preservedChanges(workbook, book)).toBeUndefined();
      expect(preservedChanges(book, workbook)).toBeUndefined();
      expect(preservedChanges(book, book)).toBeUndefined();
      await expect(preservedXlsx(original, book)).resolves.toEqual({
        status: "refused",
        reason: "edit",
      });
    },
  );
}
it.each(["own", "prototype", "non-enumerable"] as const)(
  "refuses %s hidden state before structured clone can discard it",
  async (storage) => {
    const book = change("hidden", storage);
    await expect(
      exportXlsx(book, { mode: "data-only", blocked: [] }),
    ).rejects.toMatchObject({ code: "unsupported" });
    await expect(preparePreservedXlsx(original.buffer, book)).resolves.toEqual({
      status: "refused",
      reason: "edit",
      deliveryMs: 0,
    });
  },
);

it("accepts explicit visible on a structurally typed worksheet", async () => {
  const book = change("visible");
  expect(() => encodeXlsx(book)).not.toThrow();
  await expect(preservedXlsx(original, book)).resolves.toEqual({
    status: "unchanged",
  });
});

it("blocks every copy path for a visible snapshot carrying hidden source counts", async () => {
  const snapshot = {
    ...workbook,
    sourceHiddenSheets: { hidden: 1, veryHidden: 0 },
  };
  for (const book of [
    snapshot,
    structuredClone(snapshot),
    Object.create(snapshot) as Workbook,
  ]) {
    for (const mode of ["data-only", "formatted"] as const) {
      expect(() => encodeXlsx(book, mode)).toThrow(
        expect.objectContaining({ code: "unsupported" }),
      );
      await expect(
        exportXlsx(book, { mode, blocked: [], source: "new" }),
      ).rejects.toMatchObject({ code: "unsupported" });
    }
    expect(preservedChanges(workbook, book)).toBeUndefined();
    expect(preservedChanges(book, workbook)).toBeUndefined();
    await expect(
      preparePreservedXlsx(original.buffer, book),
    ).resolves.toMatchObject({ status: "refused", reason: "edit" });
  }
});

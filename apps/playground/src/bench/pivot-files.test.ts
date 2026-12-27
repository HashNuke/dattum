import { expect, it, vi } from "vitest";
import { encodeXlsx } from "../../../../packages/xlsx/src/export.js";
import { decodeXlsx } from "../../../../packages/xlsx/src/import.js";
import { makeInventory } from "../../../../packages/xlsx/src/inventory.js";
import { readReport } from "../../../../packages/xlsx/src/report.js";
import { XlsxError } from "../../../../packages/xlsx/src/job.js";
import { pivotSourceCellLimit } from "../../../../packages/xlsx/src/limit.js";
import type { PivotFileCodec } from "./pivot-files";
import { pivotFileWorkload } from "./pivot-files";

const codec: PivotFileCodec = {
  XlsxError,
  pivotSourceCellLimit,
  async exportXlsx(book, options) {
    if (options.mode !== "formatted" || !options.pivot)
      throw Error("Missing pivot request");
    return encodeXlsx(book, options.mode, options.pivot, options.dialect)
      .buffer;
  },
  importXlsx: (bytes) => decodeXlsx(new Uint8Array(bytes)),
  inspectXlsx: async (bytes) =>
    readReport(await makeInventory(new Uint8Array(bytes))),
};
it.each(["strict", "transitional"] as const)(
  "checks the edited total and local %s source",
  async (dialect) => {
    const result = await pivotFileWorkload(200, dialect, codec);
    expect(result).toMatchObject({
      scenario: "xlsx.pivot",
      version: 1,
      dialect,
      rows: 200,
      cells: 1000,
      parts: 15,
      total: 1206,
      groups: 32,
      lastAmount: 12,
    });
  },
);
it("checks a refusal just above the source-cell ceiling without opening a file", async () => {
  const open = vi.fn();
  const result = await pivotFileWorkload(10001, "strict", {
    ...codec,
    importXlsx: open,
    inspectXlsx: open,
  });
  expect(result).toMatchObject({
    scenario: "xlsx.pivot-limit",
    rows: 10001,
    cells: 50005,
    limit: 50000,
    dialect: "strict",
  });
  expect(open).not.toHaveBeenCalled();
});
it("does not mistake an unrelated failure or missing report for success", async () => {
  await expect(
    pivotFileWorkload(10001, "strict", {
      ...codec,
      exportXlsx: async () => {
        throw Error("unavailable");
      },
    }),
  ).rejects.toThrow("unavailable");
  await expect(
    pivotFileWorkload(200, "strict", {
      ...codec,
      importXlsx: async (bytes) => ({
        ...(await codec.importXlsx(bytes)),
        pivot: undefined,
      }),
    }),
  ).rejects.toThrow(/report/i);
  await expect(
    pivotFileWorkload(200, "strict", {
      ...codec,
      inspectXlsx: async (bytes) => {
        const graph = await codec.inspectXlsx(bytes);
        return {
          ...graph,
          parts: graph.parts.filter((p) => p.role !== "pivotCacheRecords"),
        };
      },
    }),
  ).rejects.toThrow(/package/i);
});
it.each([
  "duplicate owner",
  "missing records",
  "wrong path",
  "unrelated id",
] as const)(
  "rejects a mismatched native report graph with %s",
  async (caseName) => {
    await expect(
      pivotFileWorkload(200, "strict", {
        ...codec,
        async importXlsx(bytes) {
          const result = await codec.importXlsx(bytes);
          const observedParts = result.observedParts.map((link) => ({
            ...link,
          }));
          const definitions = observedParts.filter((x) =>
            x.type.endsWith("/pivotCacheDefinition"),
          );
          if (caseName === "duplicate owner")
            Object.assign(definitions[1], definitions[0]);
          if (caseName === "unrelated id") definitions[0].id = "different";
          return {
            ...result,
            observedParts:
              caseName === "missing records"
                ? observedParts.filter(
                    (x) => !x.type.endsWith("/pivotCacheRecords"),
                  )
                : observedParts,
          };
        },
        async inspectXlsx(bytes) {
          const graph = await codec.inspectXlsx(bytes);
          return {
            ...graph,
            parts: graph.parts.map((p) =>
              p.role === "pivotCacheDefinition" && caseName === "wrong path"
                ? { ...p, name: "another.xml" }
                : p,
            ),
          };
        },
      }),
    ).rejects.toThrow(/package/i);
  },
);

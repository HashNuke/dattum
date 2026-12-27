import { createHash } from "node:crypto";
import { readFileSync } from "node:fs";
import { strFromU8, unzipSync } from "fflate";
import { expect, it } from "vitest";
import { readStoredCell } from "@dattam/core";
import { decodeXlsx } from "./src/import.js";
import { exportXlsx } from "./src/index.js";

it.each([
  [
    "strict",
    "eda6870c5c903a697f0dfa10ebad39d6ce7d3efc67517eeca14a89947b665be3",
  ],
  [
    "transitional",
    "54d2e4461bb75462b533d7e3d72035daa98d900ab89debbef14deddb34e808d4",
  ],
])(
  "selects the hand-flattened %s Orders cells and records the alternative inputs",
  async (dialect, digest) => {
    const read = (name: string) =>
      new Uint8Array(
        readFileSync(
          new URL(
            "./fixtures/" + name + "-" + dialect + ".xlsx",
            import.meta.url,
          ),
        ),
      );
    const input = read("alternate");
    expect(createHash("sha256").update(input).digest("hex")).toBe(digest);
    const xml = strFromU8(unzipSync(input)["xl/worksheets/sheet1.xml"]);
    const groups = [
      ...xml.matchAll(
        /<mc:AlternateContent\b([\s\S]*?)<\/mc:AlternateContent>/g,
      ),
    ];
    expect(
      groups.map((g) =>
        [...g[1].matchAll(/<v>(\d+)<\/v>/g)].map((v) => Number(v[1])),
      ),
    ).toEqual([
      [91, 5, 37],
      [98, 10],
    ]);
    const result = await decodeXlsx(input);
    const flat = await decodeXlsx(read("dialect"));
    expect(result.workbook).toEqual(flat.workbook);
    const [orders] = result.workbook.sheets;
    expect(readStoredCell(orders, { row: 0, column: 1 })).toBe(5);
    expect(readStoredCell(orders, { row: 0, column: 2 })).toEqual({
      formula: "B1*2",
      cached: 10,
    });
    expect(result.compatibility?.parts).toEqual([
      expect.objectContaining({
        root: "worksheet",
        choices: 1,
        fallbacks: 1,
        noSelection: 0,
        skippedBranches: 3,
        blocksCopy: true,
      }),
    ]);
    await expect(
      exportXlsx(result.workbook, {
        mode: "data-only",
        blocked: result.blocked,
      }),
    ).rejects.toMatchObject({ code: "invalid" });
    expect(input).toEqual(read("alternate"));
  },
);

import { readFileSync } from "node:fs";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { expect, it, vi } from "vitest";
import { decodeXlsx } from "../../../../packages/xlsx/src/import.js";
import { preservedXlsx } from "../../../../packages/xlsx/src/preserve-output.js";
import {
  preservationWorkload,
  type PreservationCodec,
} from "./preserve-files.js";

const template = new Uint8Array(
  readFileSync(
    new URL(
      "../../../../packages/xlsx/fixtures/dialect-transitional.xlsx",
      import.meta.url,
    ),
  ),
);
const codec: PreservationCodec = {
  importXlsx: async (bytes) => ({
    ...(await decodeXlsx(new Uint8Array(bytes))),
    decodeMs: 1,
    deliveryMs: 1,
  }),
  preparePreservedXlsx: async (bytes, current) => ({
    ...(await preservedXlsx(new Uint8Array(bytes), current)),
    deliveryMs: 1,
  }),
};
it.each(["values", "formulas"] as const)(
  "measures two independent edits to a %s fixture",
  async (kind) => {
    const worker = vi.fn(codec.preparePreservedXlsx);
    const phase = vi.fn();
    const result = await preservationWorkload(
      template,
      200,
      kind,
      { ...codec, preparePreservedXlsx: worker },
      phase,
    );
    const repeat = await preservationWorkload(template, 200, kind, codec);
    expect(result).toMatchObject({
      scenario: "xlsx.preserve",
      version: 1,
      dialect: "transitional",
      rows: 200,
      columns: 52,
      populatedCells: 800,
      kind,
      formulaCells: kind === "values" ? 0 : 200,
      peakMemoryBytes: null,
    });
    expect(worker).toHaveBeenCalledTimes(2);
    expect(phase.mock.calls.map(([x]) => x)).toEqual([
      "opening",
      "first",
      "last",
    ]);
    expect(worker.mock.calls[0][0]).toBe(worker.mock.calls[1][0]);
    expect(result.runs.map((r) => r.cell)).toEqual(["B1", "B200"]);
    for (const [index, run] of result.runs.entries()) {
      expect(run.removedCaches).toBe(kind === "values" ? 0 : 200);
      expect(run.changedParts).toBe(kind === "values" ? 1 : 2);
      expect(run.retainedParts + run.changedParts).toBe(7);
      expect(run.candidateBytes).toBe(repeat.runs[index].candidateBytes);
      expect(run.retainedArchiveBytes).toBe(
        result.inputBytes + run.candidateBytes,
      );
      for (const time of [
        run.editMs,
        run.prepareMs,
        run.decodeMs,
        run.compareMs,
        run.rewriteMs,
        run.verifyMs,
        run.deliveryMs,
        run.checkMs,
      ])
        expect(time).toBeGreaterThanOrEqual(0);
    }
  },
);
it.each([0, 1, 1.5, 100001])(
  "bounds fixture generation for %s rows",
  async (rows) => {
    await expect(
      preservationWorkload(template, rows, "values", codec),
    ).rejects.toThrow(RangeError);
  },
);
it.each(["template", "cache", "untouched", "changed", "refused"])(
  "fails the benchmark on %s divergence even if timing fields are valid",
  async (fault) => {
    const corrupt: PreservationCodec = {
      ...codec,
      async preparePreservedXlsx(bytes, current) {
        const result = await codec.preparePreservedXlsx(bytes, current);
        if (result.status !== "ready") throw Error("Expected test output");
        if (fault === "template") return { ...result, bytes };
        if (fault === "refused")
          return { status: "refused", reason: "worksheet", deliveryMs: 0 };
        if (fault === "cache") return { ...result, removedCaches: 19 };
        const parts = unzipSync(new Uint8Array(result.bytes));
        const path =
          fault === "changed" ? "xl/worksheets/sheet1.xml" : "xl/styles.xml";
        parts[path] = strToU8(strFromU8(parts[path]) + " ");
        return {
          ...result,
          bytes: zipSync(parts, { mtime: new Date(2000, 0, 1) }).buffer,
        };
      },
    };
    await expect(
      preservationWorkload(template, 20, "formulas", corrupt),
    ).rejects.toThrow(/preservation/i);
  },
);

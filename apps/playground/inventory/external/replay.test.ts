import { expect, it } from "vitest";
import { inventory } from "./grid.js";
import { replay, trial } from "./replay.js";
import { mkdtempSync, rmSync, readFileSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { createHash } from "node:crypto";
import { fileURLToPath } from "node:url";

it("refuses a changed source, projection or physical control before returning a grade", async () => {
  const path = fileURLToPath(
    new URL(
      "../../../../packages/xlsx/fixtures/dialect-strict.xlsx",
      import.meta.url,
    ),
  );
  const digest = createHash("sha256").update(readFileSync(path)).digest("hex");
  const root = mkdtempSync(join(tmpdir(), "dattam-test-"));
  try {
    const json = join(root, "0.json");
    const source = { path, digest };
    const payload = {
      dateSystem: 1900,
      inputDigest: digest,
      controlDigest: digest,
      poisoned: 1,
      sheets: [
        {
          name: "Data",
          arrays: [],
          followers: [],
          cells: [["A1", { formula: "1+1", cached: 2 }]],
        },
      ],
    };
    const input = {
      source,
      cases: [],
      json,
      control: join(root, "0.xlsx"),
      jsonDigest: "",
    };
    function prepare(data: typeof payload) {
      writeFileSync(json, JSON.stringify(data));
      input.jsonDigest = createHash("sha256")
        .update(readFileSync(json))
        .digest("hex");
    }
    writeFileSync(input.control, readFileSync(path));
    prepare(payload);
    await expect(trial(input)).rejects.toThrow(/unchanged control/i);
    prepare({ ...payload, inputDigest: "other" });
    await expect(trial(input)).rejects.toThrow(/reference changed/i);
    prepare({ ...payload, controlDigest: "other" });
    await expect(trial(input)).rejects.toThrow(/source changed/i);
    writeFileSync(json, JSON.stringify({ ...payload, poisoned: 999 }));
    await expect(trial(input)).rejects.toThrow(/source changed/i);
    prepare({ ...payload, controlDigest: "other", poisoned: 999 });
    await expect(trial(input)).rejects.toThrow(/count/i);
    prepare(payload);
    await expect(
      trial({ ...input, source: { path, digest: "altered" } }),
    ).rejects.toThrow(/reference changed/i);
  } finally {
    rmSync(root, { recursive: true, force: true });
  }
});

const directory = process.env.DATTAM_GRID_DIR;
it.skipIf(!directory)(
  "replays both paths on the real ten-file suite, including changed copies and case identity",
  async () => {
    const [suite] = await inventory(directory!, ["fast-formula-parser"]);
    const origin = suite.workbooks[0].source.digest;
    const run = replay(suite);
    suite.workbooks[0].source.digest = "altered";
    suite.workbooks[0].cases.length = 0;
    suite.workbooks.pop();
    const result = await run;
    expect(result).toHaveLength(10);
    expect(result[0].digest).toBe(origin);
    expect(result.every((x) => x.load.status === "loaded")).toBe(true);
    expect(result.reduce((n, r) => n + r.changed, 0)).toEqual(1470);
    expect(result.flatMap((r) => r.engine)).toHaveLength(1465);
    expect(result.flatMap((r) => r.file)).toHaveLength(1465);
    expect(result.flatMap((r) => r.file)).toContain("exact");
    expect(result.flatMap((r) => r.engine)).toContain("unsupported");
    expect(result.flatMap((r) => r.engine)).not.toContain("reference");
    expect(JSON.stringify(result)).not.toMatch(
      /\.xlsx|excelValue|cached|function\(/i,
    );
    expect(JSON.stringify(result)).not.toContain(directory);
  },
  45000,
);

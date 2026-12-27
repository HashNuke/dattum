import { expect, it } from "vitest";
import { readFileSync, mkdtempSync, writeFileSync, rmSync } from "node:fs";
import { createHash } from "node:crypto";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import { isolate } from "./isolate.js";
import { diagnose, replayLoads, type Source } from "./load.js";
import { inventory } from "./grid.js";

const path = fileURLToPath(
  new URL(
    "../../../../packages/xlsx/fixtures/dialect-strict.xlsx",
    import.meta.url,
  ),
);
const file: Source = {
  path,
  digest: createHash("sha256").update(readFileSync(path)).digest("hex"),
};

it("checks actual bytes again and returns no cell, formula, location or cache data", async () => {
  const result = await diagnose(file);
  expect(result).toMatchObject({ status: "loaded", warnings: true });
  expect(JSON.stringify(result)).not.toMatch(/Coffee|formula|B1|fixture|.xlsx/);
  await expect(diagnose({ ...file, digest: "bad" })).rejects.toThrow(/changed/);
});

it("recovers from a stalled subprocess and an unexpected exit before the next case", async () => {
  const root = mkdtempSync(join(tmpdir(), "dattum-clock-"));
  try {
    const path = join(root, "sample.cjs");
    writeFileSync(
      path,
      `process.on("message",m=>{
    if (m==="stop")process.exit(1)
    if (m==="ok")process.send({value:[new Date().toISOString(),new Date(0).getTimezoneOffset(),Intl.DateTimeFormat().resolvedOptions().locale]});
  })`,
    );
    const runner = isolate<string, string[]>(path, 2000);
    try {
      expect(await runner.call("wait", 75)).toEqual({ status: "timeout" });
      expect(await runner.call("stop")).toEqual({ status: "terminated" });
      const job = runner.call("ok");
      await expect(runner.call("duplicate")).rejects.toThrow();
      expect(await job).toEqual({
        value: ["2026-11-09T00:00:00.000Z", 0, "en-US"],
      });
    } finally {
      runner.close();
    }
    await expect(runner.call("closed")).rejects.toThrow();
  } finally {
    rmSync(root, { recursive: true, force: true });
  }
}, 10000);

it("distinguishes launch failure from a bad workbook and leaves a valid next case available", async () => {
  const root = mkdtempSync(join(tmpdir(), "dattum-read-"));
  try {
    const invalid = join(root, "incomplete.xlsx");
    writeFileSync(invalid, "partial");
    const input = {
      path: invalid,
      digest: createHash("sha256").update("partial").digest("hex"),
    };
    const runner = isolate<Source, Awaited<ReturnType<typeof diagnose>>>(
      fileURLToPath(new URL("./read-file.ts", import.meta.url)),
    );
    try {
      await expect(
        runner.call({ ...file, digest: "different" }),
      ).rejects.toThrow(/source/i);
      const bad = await runner.call(input);
      expect(bad).toHaveProperty("value.status", "corrupt");
      expect(await runner.call(file)).toEqual({ value: await diagnose(file) });
    } finally {
      runner.close();
    }
  } finally {
    rmSync(root, { recursive: true, force: true });
  }
}, 15000);

const folder = process.env.DATTUM_GRID_DIR;
it.skipIf(!folder)(
  "runs the ten original fast-formula-parser inputs through the Dattum decoder",
  async () => {
    const [suite] = await inventory(folder!, ["fast-formula-parser"]);
    const first = suite.workbooks[0];
    const expected = { digest: first.source.digest, rows: first.cases.length };
    const run = replayLoads(suite);
    first.source.digest = "changed";
    first.cases.length = 0;
    suite.workbooks.pop();
    const results = await run;
    expect(results[0]).toMatchObject(expected);
    expect(results).toHaveLength(10);
    expect(
      results.every((row) => !["terminated", "timeout"].includes(row.status)),
    ).toBe(true);
    expect(results.reduce((n, r) => n + r.eligible, 0)).toEqual(1465);
    expect(JSON.stringify(results)).not.toContain(folder);
  },
  30000,
);

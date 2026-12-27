import { spawnSync } from "node:child_process";
import { createHash } from "node:crypto";
import { mkdtempSync, writeFileSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import { expect, it } from "vitest";
import { parseSourceReport } from "./source-summary.js";

function command(...args: string[]) {
  const file = fileURLToPath(new URL("./cli.ts", import.meta.url));
  return spawnSync(process.execPath, ["--import", "tsx", file, ...args], {
    encoding: "utf8",
    timeout: 35000,
  });
}

it("limits assertion mode to source reports", () => {
  for (const mode of ["inventory", "replay", "paths"]) {
    const result = command(mode, "poi", "--assertions");
    expect(result.status).toBe(1);
    expect(result.stderr).toMatch(/sources.*--assertions/);
    expect(result.stdout).toBe("");
  }
}, 15000);

it.skipIf(!process.env.DATTUM_GRID_DIR || !process.env.DATTUM_SOURCES_DIR)(
  "keeps single-cell evidence and array literal survival on the pinned POI and Gnumeric rows",
  () => {
    const run = command("sources", "poi", "gnumeric", "--assertions");
    expect(run.status, run.stderr).toBe(0);
    const report = parseSourceReport(run.stdout);
    const [poi, gnumeric] = report.suites.map((s) =>
      s.assertions!.groups.find((g) => g.kind === "xlsx")!,
    );
    expect(poi.completed).toEqual(3);
    expect(poi.buckets.reduce((n, b) => n + b.n, 0)).toEqual(1202);
    expect(poi.buckets.every((b) => b.source === "literal")).toBe(true);
    expect(
      poi.buckets
        .filter((b) => b.array !== "none" && b.literal === "exact")
        .reduce((n, b) => n + b.n, 0),
    ).toEqual(30);
    expect(
      gnumeric.buckets
        .filter((b) => b.array === "single")
        .reduce((n, b) => n + b.n, 0),
    ).toEqual(17);
    expect(
      gnumeric.buckets
        .filter((b) => b.array === "single" && b.history !== "exact")
        .reduce((n, b) => n + b.n, 0),
    ).toEqual(2);
    expect(run.stdout).not.toContain(process.env.DATTUM_GRID_DIR!);
  },
  40000,
);

it("verifies the projection bytes and the original source they represent", async () => {
  const { readProjection } = await import("./assertion-run.js");
  const root = mkdtempSync(join(tmpdir(), "source-proof-"));
  try {
    const path = join(root, "projection.json");
    const source = "7".repeat(64);
    const bytes = JSON.stringify({
      inputDigest: source,
      sheets: [],
      unmodelled: false,
      dateSystem: 1900,
    });
    writeFileSync(path, bytes);
    const digest = createHash("sha256").update(bytes).digest("hex");
    expect(readProjection({ path, digest, source })).toMatchObject({
      dateSystem: 1900,
    });
    expect(() =>
      readProjection({ path, digest, source: "8".repeat(64) }),
    ).toThrow(/source/i);
    writeFileSync(path, bytes + " ");
    expect(() => readProjection({ path, digest, source })).toThrow(/changed/i);
  } finally {
    rmSync(root, { recursive: true, force: true });
  }
});

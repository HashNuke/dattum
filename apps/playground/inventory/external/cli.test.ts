import { spawnSync } from "node:child_process";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
import * as hooks from "node:module";
import { expect, it } from "vitest";
import { parseSummary } from "./summary.js";

const script = fileURLToPath(new URL("./cli.ts", import.meta.url));
function command(...args: string[]) {
  return spawnSync(process.execPath, ["--import", "tsx", script, ...args], {
    encoding: "utf8",
    timeout: 25000,
  });
}
it("rejects unknown actions and output flags in inventory mode", () => {
  for (const args of [
    ["evaluate"],
    ["sources", "--calc"],
    ["sources", "--assertions", "--calc", "poi"],
    ["replay", "--assertions", "--calc"],
    ["inventory", "--save-cases", "bad.json"],
  ]) {
    const result = command(...args);
    expect(result.stdout).toEqual("");
    expect(result.status).toEqual(1);
    expect(result.stderr).toMatch(/inventory.*replay/i);
  }
}, 15000);
it.skipIf(!process.env.DATTAM_GRID_DIR)(
  "writes only validated aggregates to stdout and gates on per-case regressions",
  () => {
    const root = mkdtempSync(join(tmpdir(), "dattam-cli-"));
    try {
      const path = join(root, "observations.json");
      const args = ["replay", "fast-formula-parser"];
      const guard = join(root, "source.mjs");
      if ("registerHooks" in hooks)
        writeFileSync(
          guard,
          `import {registerHooks} from "node:module";
        registerHooks({load(url,ctx,next){if(url.includes("/packages/core/dist/"))throw Error("Used a compiled core");return next(url,ctx)}});`,
        );
      const first = spawnSync(
        process.execPath,
        ["--import", "tsx", script, ...args, "--save-cases", path],
        {
          encoding: "utf8",
          timeout: 25000,
          env: {
            ...process.env,
            ...("registerHooks" in hooks
              ? { NODE_OPTIONS: "--import " + pathToFileURL(guard).href }
              : {}),
          },
        },
      );
      expect(first.status, first.stderr).toBe(0);
      const report = parseSummary(first.stdout);
      expect(report.mode).toBe("replay");
      expect(report.suites.map((s) => s.eligible)).toEqual([1465]);
      expect(first.stdout).not.toContain(path);
      const baseline = JSON.parse(readFileSync(path, "utf8"));
      const row = baseline.suites[0].cases.find(
        (c: string[]) => c[1] === "unsupported",
      );
      row[1] = "exact";
      row[2] = "exact";
      writeFileSync(path, JSON.stringify(baseline));
      const result = command(...args, "--compare", path);
      expect(result.status).toEqual(2);
      expect(JSON.parse(result.stderr).file.lost).toBe(1);
      expect(parseSummary(result.stdout).suites).toEqual(report.suites);
      expect(result.stdout).not.toContain(row[0]);
    } finally {
      rmSync(root, { recursive: true, force: true });
    }
  },
  60000,
);

it.skipIf(!process.env.DATTAM_GRID_DIR)(
  "prints only exact original paths for an explicit sparse checkout",
  () => {
    const result = command("paths", "gnumeric");
    expect(result.status).toEqual(0);
    expect(result.stdout.trim().split("\n")).toHaveLength(14);
    expect(
      result.stdout
        .trim()
        .split("\n")
        .every((s) => /^\/samples\/excel(12)?\/[\w.-]+\.xlsx?$/.test(s)),
    ).toBe(true);
    for (const args of [[], ["ironcalc-unit"], ["poi", "gnumeric"]]) {
      const bad = command("paths", ...args);
      expect(bad.status).toBe(1);
      expect(bad.stdout).toBe("");
    }
  },
  20000,
);

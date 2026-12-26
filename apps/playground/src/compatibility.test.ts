import { expect, it } from "vitest";
import { matchesEvidence, xmlCheck } from "./compatibility";
it("does not reuse fixture validation across dialects, editions, tools or hashes", () => {
  expect(matchesEvidence(xmlCheck, { ...xmlCheck })).toBe(true);
  for (const key of Object.keys(xmlCheck)) {
    expect(matchesEvidence(xmlCheck, { ...xmlCheck, [key]: "changed" })).toBe(
      false,
    );
  }
});
it("checks the minimal embed does not load the optional file adapter", async () => {
  const { build } = await import("esbuild");
  const output = await build({
    stdin: {
      contents:
        'export {createSpreadsheet} from "@dattam/core";export {mountGrid} from "@dattam/dom"',
      resolveDir: process.cwd(),
    },
    bundle: true,
    metafile: true,
    write: false,
    platform: "browser",
    alias: {
      "@dattam/core": "./packages/core/src/index.ts",
      "@dattam/dom": "./packages/dom/src/index.ts",
    },
  });
  expect(
    Object.keys(output.metafile.inputs).some((path) =>
      /xlsx|saxes|fflate/.test(path),
    ),
  ).toBe(false);
});
import { createHash } from "node:crypto";
import { readFileSync } from "node:fs";
it("identifies the exact independently inspected output", () => {
  const file = readFileSync(
    new URL(
      "../../../packages/xlsx/fixtures/edited-output.xlsx",
      import.meta.url,
    ),
  );
  expect(createHash("sha256").update(file).digest("hex")).toBe(
    xmlCheck.artifact,
  );
});

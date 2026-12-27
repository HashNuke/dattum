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
        'export {createSpreadsheet} from "@dattum/core";export {mountGrid} from "@dattum/dom"',
      resolveDir: process.cwd(),
    },
    bundle: true,
    metafile: true,
    write: false,
    platform: "browser",
    alias: {
      "@dattum/core": "./packages/core/src/index.ts",
      "@dattum/dom": "./packages/dom/src/index.ts",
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

import summary from "./schema-summary.json";
import { targetEvidence, declarationNames } from "./schema-evidence";

it("requires the actual chosen profile and the pinned markup and OPC volumes", () => {
  const match = (choice: string, sources = summary.sources) =>
    matchesEvidence(xmlCheck, targetEvidence(choice, sources));
  expect(match("ecma")).toBe(true);
  for (const name of ["strict", "iso", "unknown"])
    expect(match(name)).toBe(false);
  for (const part of [2, 4]) {
    expect(
      match(
        "ecma",
        summary.sources.filter((s) => s.part !== part),
      ),
    ).toBe(false);
    for (const entry of [
      { sha256: "other" },
      { publication: "2030-01" },
      { edition: 6 },
    ])
      expect(
        match(
          "ecma",
          summary.sources.map((s) =>
            s.part === part ? { ...s, ...entry } : s,
          ),
        ),
      ).toBe(false);
  }
  expect(new Set(declarationNames).size).toBe(8);
  expect(declarationNames).toContain("ST_UnsignedShortHex");
});

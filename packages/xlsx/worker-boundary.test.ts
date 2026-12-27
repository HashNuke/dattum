import { fileURLToPath } from "node:url";
import { build } from "esbuild";
import { expect, it } from "vitest";

// Resolve the workspace source for attribution. The installed package check
// separately inspects the actual worker strings, where core is one module.
it("keeps transaction history code out of the three snapshot workers", async () => {
  const entries = ["worker", "preserve-worker", "inspect-worker"].map(
    (name) => "packages/xlsx/src/" + name + ".ts",
  );
  const { metafile } = await build({
    absWorkingDir: fileURLToPath(new URL("../../", import.meta.url)),
    entryPoints: entries,
    alias: {
      "@dattum/core": "./packages/core/src/index.ts",
      "@dattum/formulas/operations": "./packages/formulas/src/operations.ts",
      "@dattum/formulas": "./packages/formulas/src/index.ts",
    },
    bundle: true,
    write: false,
    outdir: "compiled-workers",
    platform: "browser",
    format: "iife",
    target: "es2022",
    minifyIdentifiers: true,
    metafile: true,
  });
  const retained: Record<string, number> = {};
  const outputs = Object.values(metafile.outputs);
  expect(outputs.map((o) => o.entryPoint).sort()).toEqual(entries.sort());
  for (const output of outputs) {
    const worker = output.entryPoint!;
    if (worker === "packages/xlsx/src/worker.ts") {
      expect(
        output.inputs["packages/core/src/workbook.ts"]?.bytesInOutput,
      ).toBeGreaterThan(0);
    }
    const emitted =
      output.inputs["packages/core/src/transactions.ts"]?.bytesInOutput;
    if (emitted) retained[worker] = emitted;
  }
  expect(retained).toEqual({});
});

import { build } from "esbuild";
import { defineConfig } from "tsdown";
import { compactWorker } from "./worker-build.ts";

// Bundle each worker into its own entry. Reopening or cancelling a job must
// work offline, and a normal reader never needs the graph or hashing code.
async function worker(entry: string) {
  const result = await build({
    entryPoints: [entry],
    bundle: true,
    format: "iife",
    platform: "browser",
    target: "es2022",
    // Without identifier minification, fresh Chromium workers decoded
    // more slowly. This also selects compact CommonJS wrappers.
    // Leave syntax and whitespace compression to compactWorker.
    minifyIdentifiers: true,
    legalComments: "inline",
    write: false,
  });
  return JSON.stringify(compactWorker(entry, result.outputFiles[0].text));
}
export default defineConfig(async () => ({
  entry: ["src/index.ts", "src/inspect.ts", "src/preserve.ts"],
  format: "esm" as const,
  dts: true,
  define: {
    __DATTUM_WORKER__: await worker("src/worker.ts"),
    __DATTUM_PRESERVE_WORKER__: await worker("src/preserve-worker.ts"),
    __DATTUM_INSPECT_WORKER__: await worker("src/inspect-worker.ts"),
  },
}));

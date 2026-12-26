import { build } from "esbuild";
import { defineConfig } from "tsdown";

// Bundle the worker into the optional entry. Restarting after cancellation
// must not require another request while the host is offline.
export default defineConfig(async () => {
  const worker = await build({
    entryPoints: ["src/worker.ts"],
    bundle: true,
    format: "iife",
    platform: "browser",
    target: "es2022",
    minify: true,
    write: false,
  });
  return {
    entry: ["src/index.ts"],
    format: "esm",
    dts: true,
    define: { __DATTAM_WORKER__: JSON.stringify(worker.outputFiles[0].text) },
  };
});

import { readFileSync } from "node:fs";
import { examplesByRoute } from "./src/routes.ts";
import { fileURLToPath } from "node:url";
import react from "@vitejs/plugin-react";
import { defineConfig } from "vite";
import { parseSourceReport } from "./inventory/external/source-summary.ts";
import { parseSummary } from "./inventory/external/summary.ts";
import { revision } from "./revision.ts";
export default defineConfig(({ command }) => ({
  define: {
    __BUILD__: JSON.stringify(revision()),
    __RECORDED_SOURCES__: JSON.stringify(
      command === "build" && !!process.env.DATTUM_SOURCES_SAMPLE,
    ),
    __RECORDED_GRID__: JSON.stringify(
      command === "build" && !!process.env.DATTUM_GRID_SAMPLE,
    ),
  },
  plugins: [
    react(),
    {
      name: "static-playgrounds",
      enforce: "post",
      generateBundle(_, bundle) {
        // Publishing a historic replay is opt-in. The explicit local report
        // is parsed and re-serialized to keep private observations out.
        if (process.env.DATTUM_SOURCES_SAMPLE) {
          const sample = parseSourceReport(
            readFileSync(process.env.DATTUM_SOURCES_SAMPLE, "utf8"),
          );
          if (sample.build.dirty !== false)
            throw Error(
              "Provide an original file report from a clean revision",
            );
          this.emitFile({
            type: "asset",
            fileName: "demos/benchmarks/sources.json",
            source: JSON.stringify(sample),
          });
        }
        if (process.env.DATTUM_GRID_SAMPLE) {
          const sample = parseSummary(
            readFileSync(process.env.DATTUM_GRID_SAMPLE, "utf8"),
          );
          if (sample.mode !== "replay" || sample.build.dirty !== false)
            throw Error("Provide a replay measured at a clean revision");
          this.emitFile({
            type: "asset",
            fileName: "demos/benchmarks/recorded.json",
            source: JSON.stringify(sample),
          });
        }
        this.emitFile({
          type: "asset",
          fileName: "THIRD_PARTY_NOTICES.txt",
          source: ["dom", "xlsx"]
            .map((name) =>
              readFileSync(
                new URL(
                  "../../packages/" + name + "/THIRD_PARTY_NOTICES",
                  import.meta.url,
                ),
                "utf8",
              ),
            )
            .join("\n"),
        });
        const index = bundle["index.html"];
        if (index?.type !== "asset") throw Error("Missing playground index");
        for (const { path } of Object.values(examplesByRoute))
          this.emitFile({
            type: "asset",
            fileName: path.slice(1) + "index.html",
            source: index.source,
          });
      },
    },
  ],
  // Preserve :dir() so nested direction changes follow HTML rather than language.
  build: { cssTarget: ["chrome120", "safari17.2", "firefox121"] },
  // Resolve the same command objects from the app and every linked workspace.
  resolve: {
    alias:
      command === "build"
        ? []
        : [
            {
              find: /^@dattum\/formulas\/operations$/,
              replacement: fileURLToPath(
                new URL(
                  "../../packages/formulas/src/operations.ts",
                  import.meta.url,
                ),
              ),
            },
            {
              find: /^@dattum\/(core|dom|formulas|react)$/,
              replacement: fileURLToPath(
                new URL("../../packages/$1/src/index.ts", import.meta.url),
              ),
            },
          ],
  },
}));

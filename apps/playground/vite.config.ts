import { readFileSync } from "node:fs";
import { examplesByRoute } from "./src/routes.ts";
import { fileURLToPath } from "node:url";
import react from "@vitejs/plugin-react";
import { defineConfig } from "vite";
import { revision } from "./revision.ts";
export default defineConfig(({ command }) => ({
  define: { __BUILD__: JSON.stringify(revision()) },
  plugins: [
    react(),
    {
      name: "static-playgrounds",
      enforce: "post",
      generateBundle(_, bundle) {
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
              find: /^@dattam\/(core|dom|react)$/,
              replacement: fileURLToPath(
                new URL("../../packages/$1/src/index.ts", import.meta.url),
              ),
            },
          ],
  },
}));

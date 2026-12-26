import { fileURLToPath } from "node:url";
import react from "@vitejs/plugin-react";
import { defineConfig } from "vite";
import { revision } from "./revision.ts";
export default defineConfig(({ command }) => ({
  define: { __BUILD__: JSON.stringify(revision()) },
  plugins: [react()],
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

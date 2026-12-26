import { fileURLToPath } from "node:url";
import react from "@vitejs/plugin-react";
import { defineConfig } from "vite";
export default defineConfig({
  plugins: [react()],
  // Resolve the same command objects from the app and every linked workspace.
  resolve: {
    alias: [
      {
        find: /^@dattam\/(core|dom|react)$/,
        replacement: fileURLToPath(
          new URL("../../packages/$1/src/index.ts", import.meta.url),
        ),
      },
    ],
  },
});

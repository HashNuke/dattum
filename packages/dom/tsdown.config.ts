import { defineConfig } from "tsdown";
import { minify } from "../compression.ts";

// Use Lucide's named ESM modules in browser builds. Keep the existing .mjs
// exports for NodeNext consumers and the icon package out of host installs.
export default defineConfig({
  minify,
  platform: "browser",
  fixedExtension: true,
  deps: { onlyBundle: ["lucide"] },
});

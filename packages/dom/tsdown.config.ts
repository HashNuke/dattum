import { defineConfig } from "tsdown";

// Use Lucide's named ESM modules in browser builds. Keep the existing .mjs
// exports for NodeNext consumers and the icon package out of host installs.
export default defineConfig({
  platform: "browser",
  fixedExtension: true,
  deps: { onlyBundle: ["lucide"] },
});

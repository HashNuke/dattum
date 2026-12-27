import { diagnose, type Source } from "./load.js";

// Child IPC has a single reader. Discard exceptional details at this boundary.
process.on("message", async (source: Source) => {
  try {
    process.send?.({ value: await diagnose(source) });
  } catch {
    process.send?.({ failed: true });
  }
});

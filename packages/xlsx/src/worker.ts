import { decodeXlsx } from "./import.js";

self.onmessage = async ({ data }: { data: { bytes: ArrayBuffer } }) => {
  try {
    const start = performance.now();
    const result = await decodeXlsx(new Uint8Array(data.bytes));
    self.postMessage({ result, decodeMs: performance.now() - start });
  } catch (error) {
    self.postMessage({
      error: error instanceof Error ? error.message : "Invalid XLSX",
    });
  }
};

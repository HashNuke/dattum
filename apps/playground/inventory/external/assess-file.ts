import { trial, type Trial } from "./replay.js";

// A failed control or a changed input invalidates the run. Never send
// workbook content, file paths or third-party exceptions to the report.
process.on("message", async (request: Trial) => {
  try {
    process.send?.({ value: await trial(request) });
  } catch {
    process.send?.({ failed: true });
  }
});

import { expect, it, vi } from "vitest";
import { writerSample } from "./writer-sample.js";
import { encodeXlsx } from "./src/export.js";
import { decodeXlsx } from "./src/import.js";

it("can reopen an export spanning a ZIP timestamp boundary", async () => {
  const book = writerSample(1900);
  let time = Date.UTC(2026, 0, 1);
  const clock = vi.spyOn(Date, "now").mockImplementation(() => (time += 2000));
  let bytes: ReturnType<typeof encodeXlsx>;
  try {
    bytes = encodeXlsx(book, "formatted");
  } finally {
    clock.mockRestore();
  }
  expect((await decodeXlsx(bytes)).workbook.sheets).toHaveLength(2);
});

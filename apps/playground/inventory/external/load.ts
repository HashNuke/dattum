import { readFileSync } from "node:fs";
import { createHash } from "node:crypto";
import { fileURLToPath } from "node:url";
import { decodeXlsx } from "../../../../packages/xlsx/src/import.js";
import { inputFailure } from "../../../../packages/xlsx/src/input-issue.js";
import { isolate } from "./isolate.js";
import type { inventory } from "./grid.js";

export type Source = { path: string; digest: string };
export type InputSuite = Awaited<ReturnType<typeof inventory>>[number];

/** Reread only the byte sequence committed to by the suite inventory. Treat
 * a source mismatch as an invalid experiment, never a workbook load failure. */
export function input(file: Source) {
  const buffer = readFileSync(file.path);
  if (createHash("sha256").update(buffer).digest("hex") !== file.digest)
    throw Error("Source changed during replay");
  return new Uint8Array(buffer);
}

/** Run the same decode function as the browser worker. Report only fixed
 * categories. Loaded workbooks can have warnings or editing restrictions. */
export async function openFile(file: Source) {
  const bytes = input(file);
  try {
    const result = await decodeXlsx(bytes);
    return {
      book: result.workbook,
      load: {
        status: "loaded" as const,
        warnings: !!result.warnings.length,
        blocked: !!result.blocked.length,
      },
    };
  } catch (error) {
    return { load: { status: inputFailure(error).code } };
  }
}
export async function diagnose(file: Source) {
  return (await openFile(file)).load;
}
export async function replayLoads(suite: InputSuite) {
  // Freeze the file identity and scored denominator together before any IPC.
  const inputs = suite.workbooks.map((book) => ({
    source: { ...book.source },
    rows: book.cases.length,
    eligible: book.cases.filter((c) => !c.skip).length,
  }));
  const reader = isolate<Source, Awaited<ReturnType<typeof diagnose>>>(
    fileURLToPath(new URL("./read-file.ts", import.meta.url)),
  );
  const output = [];
  try {
    for (const book of inputs) {
      const reply = await reader.call(book.source);
      const result = "value" in reply ? reply.value : reply;
      output.push({
        ...result,
        digest: book.source.digest,
        rows: book.rows,
        eligible: book.eligible,
      });
    }
    if (output.every((r) => r.status === "terminated"))
      throw Error("No reader process completed.");
    return output;
  } finally {
    reader.close();
  }
}

import { importXlsx } from "@dattum/xlsx";
import { preparePreservedXlsx } from "@dattum/xlsx/preserve";
import template from "../../../../packages/xlsx/fixtures/dialect-transitional.xlsx?url&inline";
import { preservationWorkload, type CopyWorkload } from "./preserve-files";

// Keep fixture building and the independent byte comparisons off the UI
// thread. Each file call has its own normal worker and 60-second timeout.
self.onmessage = async ({
  data,
}: {
  data: { rows: number; kind: CopyWorkload };
}) => {
  try {
    const bytes = Uint8Array.from(atob(template.split(",")[1]), (c) =>
      c.charCodeAt(0),
    );
    const report = await preservationWorkload(
      bytes,
      data.rows,
      data.kind,
      { importXlsx, preparePreservedXlsx },
      (step) => self.postMessage({ step }),
    );
    self.postMessage({ report });
  } catch {
    self.postMessage({ failed: true });
  }
};

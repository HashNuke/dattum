import { sheetWorkload } from "./bench/worksheet-sheets";
import { mergeWorkload } from "./bench/worksheet-merge";
import { reviewWorkload } from "./bench/change-review";
import { clearWorkload } from "./bench/worksheet-clear";
import { worksheetPivotWorkload } from "./bench/worksheet-pivots";
import { tableWorkload } from "./bench/named-tables";
import { listWorkload } from "./bench/lists";
// Terminating the worker cancels the fixture and its workload in one step.
self.onmessage = async ({ data }) => {
  try {
    self.postMessage(
      data.kind === "sheets"
        ? await sheetWorkload(data.rows)
        : data.kind === "merge"
          ? mergeWorkload(data.rows)
          : data.kind === "changes"
            ? reviewWorkload(data.rows)
            : data.kind === "clear"
              ? await clearWorkload(data.rows)
              : data.kind === "pivot"
                ? worksheetPivotWorkload(data.rows)
                : data.kind === "table"
                  ? tableWorkload(data.rows)
                  : listWorkload(data.rows),
    );
  } catch {
    // A rejected promise does not trigger the parent worker's error handler.
    self.postMessage(null);
  }
};

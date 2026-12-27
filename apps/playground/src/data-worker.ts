import { addressWorkload } from "./bench/worksheet-addresses";
import { sheetWorkload } from "./bench/worksheet-sheets";
import { mergeWorkload } from "./bench/worksheet-merge";
import { reviewWorkload } from "./bench/change-review";
import { clearWorkload } from "./bench/worksheet-clear";
import { worksheetPivotWorkload } from "./bench/worksheet-pivots";
import { tableWorkload } from "./bench/named-tables";
import { listWorkload } from "./bench/lists";
const workloads = {
  addresses: addressWorkload,
  sheets: sheetWorkload,
  merge: mergeWorkload,
  changes: reviewWorkload,
  clear: clearWorkload,
  pivot: worksheetPivotWorkload,
  table: tableWorkload,
  list: listWorkload,
};

// Terminating the worker cancels the fixture and its workload in one step.
self.onmessage = async ({
  data,
}: MessageEvent<{ kind: keyof typeof workloads; rows: 50000 | 100000 }>) => {
  try {
    if (
      !Object.hasOwn(workloads, data.kind) ||
      (data.rows !== 50000 && data.rows !== 100000)
    )
      throw Error("Unknown measurement");
    self.postMessage(await workloads[data.kind](data.rows));
  } catch {
    // A rejected promise does not trigger the parent worker's error handler.
    self.postMessage(null);
  }
};

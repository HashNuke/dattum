import { tableWorkload } from "./bench/named-tables";
import { listWorkload } from "./bench/lists";
// Terminating the worker cancels the fixture and its workload in one step.
self.onmessage = ({ data }) =>
  self.postMessage(
    data.kind === "table" ? tableWorkload(data.rows) : listWorkload(data.rows),
  );

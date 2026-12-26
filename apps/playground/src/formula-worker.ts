import { insertPairWorkload } from "./bench/worksheet-insert";
import { traceWorkload } from "./bench/trace";
import { insertionWorkload } from "./transform-model";
import { dependencyWorkload } from "./dependency-model";
import { calculateWorkload } from "./formulas";
// Keep stress fixtures off the rendering thread. Termination cancels the entire isolated run.
self.onmessage = ({ data }) =>
  self.postMessage(
    data.mode === "insertPair"
      ? insertPairWorkload(data.rows)
      : data.mode === "trace"
        ? traceWorkload(data.rows)
        : data.mode === "insert"
          ? insertionWorkload(data.rows)
          : data.mode === "lookup"
            ? dependencyWorkload(data.rows)
            : calculateWorkload(data.rows, data.mode),
  );

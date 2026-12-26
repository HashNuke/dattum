import { dependencyWorkload } from "./dependency-model";
import { calculateWorkload } from "./formulas";
// Keep stress fixtures off the rendering thread. Termination cancels the entire isolated run.
self.onmessage = ({ data }) =>
  self.postMessage(
    data.mode === "lookup"
      ? dependencyWorkload(data.rows)
      : calculateWorkload(data.rows, data.mode),
  );

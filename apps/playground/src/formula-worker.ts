import { calculateWorkload } from "./formulas";
// Keep stress fixtures off the rendering thread. Termination cancels the entire isolated run.
self.onmessage = ({ data }) =>
  self.postMessage(calculateWorkload(data.rows, data.mode));

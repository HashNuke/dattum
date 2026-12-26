import { pivotRun } from "./pivot";
self.onmessage = ({ data }) =>
  self.postMessage(pivotRun(data.rows, data.regions));

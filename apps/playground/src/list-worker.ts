import { listWorkload } from "./bench/lists";
// Terminating the worker cancels the fixture and its workload in one step.
self.onmessage = ({ data }) => self.postMessage(listWorkload(data));

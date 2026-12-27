import { runInNewContext } from "node:vm";
import { expect, it } from "vitest";
import { compactWorker } from "./worker-build.js";

it("keeps classic worker semantics and inline legal notices without a second file", () => {
  const script = compactWorker(
    "worker.js",
    `"use strict";
    (() => {
      /*! @license Example worker notice */
      const unused = "dead branch";
      globalThis.send((function() { return this; })() === undefined);
    })();`,
  );
  expect(script).toContain("@license Example worker notice");
  expect(script).not.toContain("dead branch");
  const calls: unknown[] = [];
  runInNewContext(script, { send: (v: unknown) => calls.push(v) });
  expect(calls).toEqual([true]);
});

it("fails the build if a worker cannot be minified", () => {
  expect(() => compactWorker("worker.js", "function {")).toThrow();
});

import { expect, it } from "vitest";
import { mkdtempSync, readFileSync, rmSync, statSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { caseSet, comparison, record, save } from "./compare.js";
import type { Batch } from "./measure.js";

const build = {
  revision: "b".repeat(40),
  lockHash: "c".repeat(64),
  dirty: false,
};
function original(): Batch {
  const digest = "0".repeat(64);
  return {
    source: { digest },
    cases: [1, 2, 3, 4].map((i) => ({
      sheet: "Private",
      id: "name" + i,
      ref: "A" + i,
      functions: [],
      excelValue: 80001,
      skip: i === 4 ? "volatile" : undefined,
    })),
    result: {
      digest,
      load: { status: "loaded", warnings: false, blocked: false },
      changed: 4,
      file: ["exact", "value", "tolerance"],
      engine: ["exact", "value", "tolerance"],
    },
  };
}
function run(book = original()) {
  return record(build, [caseSet("poi", [book])]);
}
it("catches individual losses hidden by improvements and downgrades to tolerance", () => {
  const before = JSON.stringify(run());
  const next = original();
  next.result.file = ["value", "exact", "tolerance"];
  next.result.engine = ["value", "exact", "tolerance"];
  const almost = original();
  almost.result.file[0] = "tolerance";
  almost.result.engine[0] = "tolerance";
  expect(comparison(before, run(almost)).engine.lost).toBe(1);
  expect(comparison(before, run(next))).toMatchObject({
    file: { lost: 1, gained: 1 },
    engine: { lost: 1, gained: 1 },
    workbooks: { lost: 0, gained: 0 },
  });
  expect(comparison(before, run()).file.lost).toEqual(0);
  expect(before).not.toMatch(/Private|name1|80001|A2|volatile/);
});
it("checks file acceptance separately, even in a workbook with no eligible cases", () => {
  const empty = original();
  empty.cases = [];
  empty.result.file = [];
  empty.result.engine = [];
  const before = JSON.stringify(run(empty));
  empty.result.load = { status: "corrupt" };
  expect(comparison(before, run(empty)).workbooks.lost).toEqual(1);
});
it("refuses incompatible case identities, policies, builds and unknown outcomes", () => {
  const next = run();
  for (const change of [
    { scoring: "other" },
    { version: 2 },
    { grid: "no" },
    { build: {} },
    { suites: [] },
    { suites: [...next.suites, ...next.suites] },
  ])
    expect(() =>
      comparison(JSON.stringify({ ...next, ...change }), next),
    ).toThrow();
  const old = JSON.stringify(next);
  expect(() => comparison(old.replace('"exact"', '"foo"'), next)).toThrow();
  for (const field of ["sheet", "ref", "id", "skip"] as const) {
    const copy = original();
    copy.cases[0][field] = "changed";
    expect(() => comparison(old, run(copy))).toThrow();
  }
});
it("only saves a fresh private file outside the source tree", () => {
  const root = mkdtempSync(join(tmpdir(), "dattum-comparison-"));
  try {
    const path = join(root, "results.json");
    save(path, run());
    expect(statSync(path).mode & 0o077).toBe(0);
    expect(comparison(readFileSync(path, "utf8"), run()).file.lost).toBe(0);
    expect(() => save(path, run())).toThrow();
    expect(() => save("local-results.json", run())).toThrow();
  } finally {
    rmSync(root, { recursive: true, force: true });
  }
});
it("ties each pair of case outcomes to its own file status", () => {
  for (const [status, file, engine] of [
    ["loaded", "interrupted", "load"],
    ["timeout", "exact", "exact"],
    ["loaded", "exact", "unsupported"],
    ["corrupt", "value", "value"],
    ["loaded", "value", "interrupted"],
    ["loaded", "missing", "formula"],
  ]) {
    const old = JSON.parse(JSON.stringify(run()));
    old.suites[0].workbooks[0][1] = status;
    old.suites[0].cases[0].splice(1, 2, file, engine);
    expect(() => comparison(JSON.stringify(old), run())).toThrow();
  }
  const two = record(build, [caseSet("poi", [original(), original()])]);
  const edit = JSON.parse(JSON.stringify(two));
  edit.suites[0].workbooks[0][2] = 4;
  edit.suites[0].workbooks[1][2] = 2;
  expect(() => comparison(JSON.stringify(edit), two)).toThrow();
});

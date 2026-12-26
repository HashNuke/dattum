import { it, expect } from "vitest";
import { compareReports } from "./compare";
import { run } from "./runner";
const env = {
  runtime: "test",
  target: "node" as const,
  os: "test",
  cpu: null,
  memoryBytes: null,
  revision: "a",
  dirty: false,
  lockHash: "x",
  viewport: null,
  locale: "en",
};
async function reports() {
  const first = [
    await run(
      {
        mode: "table",
        scenario: "all",
        rows: 200,
        seed: 42,
        samples: 2,
        warmups: 0,
      },
      env,
    ),
  ];
  first[0].cases[0].durationsMs = [1, 3];
  return { first, next: structuredClone(first) };
}
it("matches cases independently of order and reports raw median changes without relying on stored summaries", async () => {
  const { first, next } = await reports();
  next[0].cases[0].durationsMs = [3, 5];
  next[0].environment.revision = "b";
  next[0].cases.reverse();
  const result = compareReports(first, next);
  expect(result.status).toBe("comparable");
  expect(
    result.rows.find((row) => row.key.includes("core.create")),
  ).toMatchObject({ deltaMs: 2, percent: 100 });
  first[0].cases[0].durationsMs = [0, 0];
  expect(
    compareReports(first, next).rows.find((row) =>
      row.key.includes("core.create"),
    )?.percent,
  ).toBeNull();
});
it("reports bad checks, missing cases and field-level mismatches separately", async () => {
  const { first, next } = await reports();
  next[0].cases[0].notifications = 123;
  expect(compareReports(first, next).status).toBe("incorrect");
  next[0].cases[0].notifications = 0;
  next[0].cases[0].digest = "different";
  expect(compareReports(first, next).status).toBe("incorrect");
  next[0].cases.shift();
  next[0].options.seed++;
  next[0].environment.runtime = "different";
  const result = compareReports(first, next);
  expect(result.status).toBe("incompatible");
  expect(result.issues.join(" ")).toMatch(/core.create/);
  expect(result.issues.join(" ")).toMatch(/seed/);
  expect(result.issues.join(" ")).toMatch(/runtime/);
  expect(result.rows).toHaveLength(0);
  expect(() => compareReports(first, { scenario: "xlsx.roundtrip" })).toThrow(
    /xlsx.roundtrip/,
  );
});

import { metrics } from "./compare";
it("validates the known view contract and rejects incomplete or incompatible runs", () => {
  const view = {
    scenario: "view.scroll",
    version: 1,
    fixture: "stock-wide-v1",
    inputDigest: "data",
    seed: 42,
    rows: 50000,
    columns: 52,
    inspector: false,
    preset: "smoke",
    source: "production",
    environment: {
      ...env,
      target: "browser",
      viewport: { width: 800, height: 600, scale: 1 },
    },
    status: "passed",
    mounted: 10,
    bound: 72,
    gridWidth: 150,
    gridHeight: 180,
    inspectorNodes: 0,
    peakMemoryBytes: null,
    digest: "ok",
    timings: Object.fromEntries(metrics.map((m) => [m, [10]])),
  };
  expect(compareReports(view, view).rows).toHaveLength(metrics.length);
  for (const patch of [
    { rows: 100000 },
    { inspector: true, inspectorNodes: 2 },
    { source: "automation" },
    { inputDigest: "changed" },
    { timings: {} },
  ])
    expect(compareReports(view, { ...view, ...patch }).status).toBe(
      "incompatible",
    );
  for (const patch of [
    { mounted: 73 },
    { mounted: 300000, bound: 300000 },
    { status: "failed", timings: {}, error: "A1 wrong" },
    { status: "failed" },
    { digest: "changed" },
  ])
    expect(compareReports(view, { ...view, ...patch }).status).toBe(
      "incorrect",
    );
  expect(() => compareReports(view, { ...view, version: 2 })).toThrow();
});
it("rejects unexpected listeners", async () => {
  const { first, next } = await reports();
  next[0].cases.push({ ...next[0].cases[0], listeners: 10000 });
  expect(() => compareReports(first, next)).toThrow();
});

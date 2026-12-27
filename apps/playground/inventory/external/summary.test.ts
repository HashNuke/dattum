import { it, expect } from "vitest";
import { baseline, inventoryReport, parseSummary, totals } from "./summary.js";

const build = {
  revision: "e".repeat(40),
  lockHash: "a".repeat(64),
  dirty: false,
};
const payload = () => inventoryReport(baseline, build);
it("reports fixed reference counts, separately from Dattam outcomes", () => {
  const parsed = parseSummary(JSON.stringify(payload()));
  expect(parsed.mode).toBe("inventory");
  expect(totals(parsed.suites)).toEqual({
    files: 1796,
    withoutCases: 13,
    rows: 103758,
    eligible: 102516,
    excluded: 1242,
    spills: 1596,
  });
  expect(parsed).not.toHaveProperty("passed");
  const poi = parsed.suites.find((s) => s.name === "poi")!;
  expect(totals([poi])).toMatchObject({
    files: 29,
    rows: 3182,
    eligible: 3178,
    spills: 38,
  });
  expect(
    parseSummary(JSON.stringify(inventoryReport([poi], build))).suites,
  ).toEqual([poi]);
});

it("rejects malformed, stale, untrusted or duplicate aggregate counts", () => {
  const ref = payload();
  const first = ref.suites[0];
  const invalid = [
    "broken",
    "[]",
    JSON.stringify({ ...ref, suites: [] }),
    JSON.stringify({ ...ref, suites: [first, first] }),
    ...[
      { rows: first.rows + 1 },
      { files: 0 },
      { eligible: first.eligible - 1 },
      { withoutCases: -1 },
      { name: "fake" },
      { skips: { arbitrary: 5 } },
      { formula: "=A1" },
      { spills: 0.5 },
    ].map((s) => JSON.stringify({ ...ref, suites: [{ ...first, ...s }] })),
    ...[
      { mode: "excel" },
      { version: 0 },
      { grid: "0".repeat(40) },
      { oracle: "unknown" },
      { build: { ...build, revision: "abc" } },
      { passed: 17 },
      { license: "" },
    ].map((meta) => JSON.stringify({ ...ref, ...meta })),
  ];
  for (const entry of invalid)
    expect(() => parseSummary(entry)).toThrow(/summary/i);
});

it("isolates validation constants from a caller's local view", () => {
  const record = baseline[0];
  const reasons: Record<string, number> = record.skips;
  const prior = reasons.volatile;
  try {
    Object.assign(record.skips, { volatile: 50000 });
    expect(() => payload()).toThrow();
  } finally {
    Object.assign(record.skips, { volatile: prior });
  }
});
it("distinguishes a source archive from a measured checkout", () => {
  for (const meta of [
    { ...build, revision: null },
    { ...build, dirty: null },
  ])
    expect(() => inventoryReport(baseline, meta)).toThrow();
  expect(
    inventoryReport(baseline, { ...build, revision: null, dirty: null }).build
      .revision,
  ).toBeNull();
});

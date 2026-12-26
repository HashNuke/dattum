import { it, expect } from "vitest";
import { browserOptions, verifyReport } from "./browser-options";
it("defaults to all four smoke cases and validates flags", () => {
  expect(browserOptions([])).toMatchObject({ path: "all", preset: "smoke" });
  expect(
    browserOptions([
      "--rows",
      "200",
      "--path",
      "react",
      "--out",
      "x.json",
      "--preset",
      "standard",
    ]),
  ).toMatchObject({ path: "react", preset: "standard", out: "x.json" });
  for (const args of [
    ["--rows", "50000"],
    ["--path", "unknown"],
    ["--out"],
    ["--typo", "1"],
    ["--preset", "fast"],
  ])
    expect(() => browserOptions(args)).toThrow();
});
it("rejects incomplete or failed downloads", () => {
  const opts = browserOptions([]);
  for (const report of [
    { status: "passed", results: [] },
    { status: "failed" },
    null,
  ]) {
    expect(() => verifyReport(report, opts)).toThrow();
  }
});
import { replay } from "./replay";
it("requires the expected fixture and timings for each observed stage", async () => {
  const options = browserOptions(["--path", "react"]);
  const sample = await replay("presenter");
  const valid = {
    scenario: "presentation.replay",
    version: 1,
    status: "passed",
    environment: { target: "browser", runtime: "test" },
    rows: 200,
    seed: 42,
    samples: 1,
    warmups: 0,
    paths: ["react"],
    results: [
      { ...sample, path: "react", mountedCells: 1600, focus: "selected" },
    ],
  };
  for (const timing of Object.values(sample.stages))
    timing.domMs = timing.frameMs = 1;
  verifyReport(valid, options);
  for (const corrupt of [
    { inputDigest: "WRONG" },
    { mountMs: null },
    ...["modelMs", "dispatchMs", "frameMs", "domMs", "presenterMs"].map(
      (key) => ({
        stages: {
          ...sample.stages,
          commit: { ...sample.stages.commit, [key]: null },
        },
      }),
    ),
  ]) {
    expect(() =>
      verifyReport(
        { ...valid, results: [{ ...valid.results[0], ...corrupt }] },
        options,
      ),
    ).toThrow();
  }
});
it("opts into large sheets separately from presentation paths", () => {
  const args = ["--scenario", "view.scroll"];
  expect(browserOptions(args)).toMatchObject({
    rows: "50000",
    inspector: "on",
    preset: "smoke",
  });
  expect(
    browserOptions([...args, "--rows", "100000", "--inspector", "off"]),
  ).toMatchObject({ rows: "100000", inspector: "off" });
  for (const flags of [
    ["--inspector", "on"],
    [...args, "--path", "react"],
    [...args, "--rows", "200"],
    [...args, "--inspector", "no"],
  ])
    expect(() => browserOptions(flags)).toThrow();
});
import { metrics } from "./compare";
it("validates the requested grid and the final revision of the downloaded view", () => {
  const opts = browserOptions(["--scenario", "view.scroll"]);
  const run = {
    scenario: "view.scroll",
    version: 1,
    fixture: "stock-wide-v1",
    inputDigest: "4fbb13e5",
    seed: 42,
    rows: 50000,
    columns: 52,
    inspector: true,
    preset: "smoke",
    source: "production",
    environment: {
      runtime: "Chromium",
      target: "browser",
      os: "linux",
      locale: "en",
      cpu: null,
      memoryBytes: null,
      revision: null,
      dirty: false,
      lockHash: null,
      viewport: { width: 1250, height: 800, scale: 1 },
    },
    status: "passed",
    mounted: 242,
    bound: 242,
    gridWidth: 856,
    gridHeight: 505,
    inspectorNodes: 13,
    peakMemoryBytes: null,
    digest: "AZ49999=-7@1",
    timings: Object.fromEntries(metrics.map((m) => [m, [10]])),
  };
  verifyReport(run, opts);
  for (const patch of [
    { rows: 100000 },
    {
      environment: {
        ...run.environment,
        viewport: { width: 390, height: 844, scale: 2 },
      },
    },
    { digest: "AZ49999=-7@2" },
    { inputDigest: "bogus" },
    { timings: {} },
    { status: "failed" },
    { source: "development" },
  ])
    expect(() => verifyReport({ ...run, ...patch }, opts)).toThrow();
});

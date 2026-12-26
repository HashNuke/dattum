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

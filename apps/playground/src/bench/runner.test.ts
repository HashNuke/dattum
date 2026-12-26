import { it, expect, vi } from "vitest";
import { run, reportsSchema, reportSchema, summary } from "./runner";
import * as scenarios from "./scenarios";
const env = {
  runtime: "test",
  os: "test",
  cpu: null,
  memoryBytes: null,
  revision: null,
  dirty: null,
  lockHash: null,
  locale: "en",
  viewport: null,
  target: "node" as const,
};
const options = {
  mode: "table" as const,
  rows: 200,
  seed: 42,
  scenario: "core.create" as const,
  samples: 2,
  warmups: 1,
};
it("keeps measured samples, excludes warmups, validates serialized reports", async () => {
  const progress = vi.fn();
  const report = await run(options, env, { progress });
  expect(progress).toHaveBeenCalledTimes(3);
  expect(report.cases[0].durationsMs).toHaveLength(2);
  expect(report.cases[0].p95Ms).toBeNull();
  expect(report.cases[0].status).toBe("passed");
  expect(reportSchema.parse(JSON.parse(JSON.stringify(report)))).toEqual(
    report,
  );
  expect(reportsSchema.parse(JSON.parse(JSON.stringify([report])))).toEqual([
    report,
  ]);
  expect(reportSchema.safeParse({ ...report, version: 0 }).success).toBe(false);
  expect((await run(options, env)).cases[0].digest).toBe(
    report.cases[0].digest,
  );
});
it("summarizes using median and nearest-rank p95", () => {
  expect(summary([2, 4, 1, 3])).toEqual({ medianMs: 2.5, p95Ms: null });
  expect(summary(Array.from({ length: 30 }, (_, i) => 30 - i))).toEqual({
    medianMs: 15.5,
    p95Ms: 29,
  });
});
it("reports cancellation between samples", async () => {
  const controller = new AbortController();
  const report = await run({ ...options, warmups: 0 }, env, {
    signal: controller.signal,
    progress: () => controller.abort(),
  });
  expect(report.cases[0]).toMatchObject({
    status: "cancelled",
    durationsMs: [expect.any(Number)],
  });
});
it("retains failures and rejects invalid workloads", async () => {
  const spy = vi.spyOn(scenarios, "check").mockImplementationOnce(() => {
    throw Error("bad output");
  });
  try {
    expect((await run(options, env)).cases[0]).toMatchObject({
      status: "failed",
      reason: "bad output",
    });
  } finally {
    spy.mockRestore();
  }
  await expect(run({ ...options, samples: 0 }, env)).rejects.toThrow();
  await expect(
    run({ ...options, mode: "spreadsheet", scenario: "table.sort" }, env),
  ).rejects.toThrow();
});
it("skips unsafe browser sizes without generating a large fixture", async () => {
  const report = await run(
    { ...options, rows: 50000 },
    { ...env, target: "browser" },
  );
  expect(report.cases[0]).toMatchObject({
    status: "skipped",
    reason: expect.stringMatching(/CLI/),
  });
});
it("checks deadlines again after yielding before starting the next sample", async () => {
  let time = 0;
  const clock = vi.spyOn(performance, "now").mockImplementation(() => time);
  try {
    const report = await run({ ...options, timeoutMs: 10, warmups: 0 }, env, {
      yieldControl: async () => {
        time = 11;
      },
    });
    expect(report.cases[0]).toMatchObject({
      status: "timeout",
      durationsMs: [0],
    });
  } finally {
    clock.mockRestore();
  }
});

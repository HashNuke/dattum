import { parseArgs } from "node:util";
import { z } from "zod";
import { paths, steps } from "./replay.ts";
const string = { type: "string" } as const;
export function browserOptions(args: string[]) {
  const { values } = parseArgs({
    args,
    options: { path: string, preset: string, out: string, rows: string },
  });
  return z
    .object({
      path: z.enum([...paths, "all"]).default("all"),
      preset: z.enum(["smoke", "standard"]).default("smoke"),
      rows: z.literal("200").default("200"),
      out: z.string().trim().min(1).optional(),
    })
    .parse(values);
}
const timing = z.number().nonnegative();
const optional = timing.nullable();
const schema = z.object({
  scenario: z.literal("presentation.replay"),
  version: z.literal(1),
  status: z.literal("passed"),
  environment: z.object({ target: z.literal("browser"), runtime: z.string() }),
  rows: z.literal(200),
  seed: z.literal(42),
  samples: z.int(),
  warmups: z.int(),
  paths: z.array(z.enum(paths)),
  results: z.array(
    z.object({
      path: z.enum(paths),
      digest: z.literal("210cc1e6"),
      inputDigest: z.string().min(1),
      setupMs: timing,
      mountMs: optional,
      disposeMs: timing,
      publications: z.literal(3),
      emissions: z.literal(8).nullable(),
      leakedCallbacks: z.literal(0),
      mountedCells: z.literal(1600).nullable(),
      focus: z.literal("selected").nullable(),
      stages: z.record(
        z.enum(steps),
        z.object({
          dispatchMs: optional,
          modelMs: optional,
          presenterMs: optional,
          domMs: optional,
          frameMs: optional,
        }),
      ),
    }),
  ),
});
/** Reject partial runs, even if a stale download claims success. */
export function verifyReport(
  data: unknown,
  options: ReturnType<typeof browserOptions>,
) {
  const report = schema.parse(data);
  const selected = options.path === "all" ? paths : [options.path];
  const standard = options.preset === "standard";
  if (
    report.paths.join() !== selected.join() ||
    report.samples !== (standard ? 30 : 1) ||
    report.warmups !== (standard ? 5 : 0) ||
    report.results.length !== selected.length * report.samples
  )
    throw Error("Unexpected presentation run");
  for (const [i, result] of report.results.entries()) {
    const rendered = result.path === "dom" || result.path === "react";
    if (
      result.path !== selected[Math.floor(i / report.samples)] ||
      result.inputDigest !== "01602950" ||
      (result.path === "core") !== (result.mountMs === null) ||
      rendered !== (result.mountedCells !== null) ||
      rendered !== (result.focus !== null) ||
      (result.path === "core") !== (result.emissions === null)
    )
      throw Error("Invalid sample " + i);
    for (const step of steps) {
      const t = result.stages[step];
      const publishes =
        step === "select" || step === "commit" || step === "sort";
      const presented = result.path !== "core";
      if (
        (presented || publishes) !== (t.dispatchMs !== null) ||
        publishes !== (t.modelMs !== null) ||
        presented !== (t.presenterMs !== null) ||
        rendered !== (t.frameMs !== null) ||
        (rendered &&
          step !== "type" &&
          step !== "replace" &&
          t.domMs === null) ||
        (!rendered && t.domMs !== null)
      )
        throw Error(
          "Missing or unexpected timing for " + result.path + " " + step,
        );
    }
  }
}

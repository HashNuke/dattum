import { expect, it, vi } from "vitest";
import { mkdtemp, readFile, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { examples } from "./example-mode";
import { runExamples, runStep, type Step } from "./example-runner";

function record() {
  const calls: Step[] = [];
  return {
    calls,
    execute: async (step: Step) => {
      calls.push(step);
    },
  };
}

it("builds once and runs all seven opt-in walkthroughs in order", async () => {
  const { calls, execute } = record();
  const env = {
    DATTUM_CHROMIUM: "/bin/chromium",
    DATTUM_OUTPUT: "reports",
    npm_execpath: "/npm/cli.js",
  };
  await runExamples([], env, execute);
  expect(calls.map((s) => s.name)).toEqual([
    "build",
    "grid",
    "agents",
    "formulas",
    "filters",
    "formatting",
    "pivots",
    "collaboration",
  ]);
  expect(calls[0]).toMatchObject({
    command: process.execPath,
    args: [env.npm_execpath, "run", "build"],
  });
  for (const step of calls.slice(1)) {
    expect(step).toMatchObject({
      command: process.execPath,
      args: [
        "--import",
        "tsx",
        "apps/playground/check-" + step.name + ".ts",
        "--measure",
      ],
      env,
      log: join("reports", step.name + ".log"),
    });
  }
});

it("respects order and forwards the grid target", async () => {
  const { calls, execute } = record();
  await runExamples(["filters", "agents"], {}, execute);
  expect(calls.map((s) => s.name)).toEqual(["build", "filters", "agents"]);
  const env = { DATTUM_URL: "http://localhost:5173/" };
  await runExamples(["grid"], env, execute);
  expect(calls.at(-1)).toMatchObject({ name: "grid", env });
});

it("handles help and rejects every invalid selection before the build", async () => {
  const execute = vi.fn();
  const help = await runExamples(["--help"], {}, execute);
  for (const name of examples) expect(help).toContain(name);
  for (const args of [
    ["grid", "grid"],
    ["formulas", "--help"],
    ["unknown"],
    ["../grid"],
    ["--measure"],
  ]) {
    await expect(runExamples(args, {}, execute)).rejects.toThrow();
  }
  await expect(
    runExamples(
      ["grid", "agents"],
      { DATTUM_URL: "https://example.org/" },
      execute,
    ),
  ).rejects.toThrow(/DATTUM_URL/);
  expect(execute).not.toHaveBeenCalled();
});

it.each(["build", "grid"])(
  "stops and identifies skipped checks on a %s failure",
  async (name) => {
    const execute = vi.fn(async (step: Step) => {
      if (step.name === name) throw Error("interrupted by SIGTERM");
    });
    await expect(
      runExamples(["grid", "filters", "pivots"], {}, execute),
    ).rejects.toThrow(new RegExp(name + ".*SIGTERM.*filters, pivots"));
    expect(execute).toHaveBeenCalledTimes(name === "build" ? 1 : 2);
  },
);

it("records stdout and rejects child errors and interruptions", async () => {
  const dir = await mkdtemp(join(tmpdir(), "dattum-examples-"));
  const log = join(dir, "reports", "grid.log");
  const step: Step = {
    name: "grid",
    command: process.execPath,
    env: { DATTUM_TEST: "marker" },
    args: ["-e", "console.log(process.env.DATTUM_TEST)"],
    log,
  };
  try {
    await runStep(step);
    expect((await readFile(log, "utf8")).trim()).toBe("marker");
    await expect(
      runStep({ ...step, args: ["-e", "process.exit(3)"] }),
    ).rejects.toThrow(/3/);
    if (process.platform !== "win32")
      await expect(
        runStep({
          ...step,
          args: ["-e", "process.kill(process.pid,'SIGTERM')"],
        }),
      ).rejects.toThrow(/SIGTERM/);
    await expect(
      runStep({ ...step, command: join(dir, "missing") }),
    ).rejects.toThrow(/ENOENT/);
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

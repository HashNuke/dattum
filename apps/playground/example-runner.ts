import { spawn } from "node:child_process";
import { once } from "node:events";
import { mkdir, writeFile } from "node:fs/promises";
import { dirname, join } from "node:path";
import { exampleMode, examples, type Example } from "./example-mode.js";

export interface Step {
  name: "build" | Example;
  command: string;
  args: string[];
  env: NodeJS.ProcessEnv;
  log?: string;
}

/** Mirror the small walkthrough summaries to the evidence directory, including failed runs. */
export async function runStep({ command, args, env, log }: Step) {
  if (log) await mkdir(dirname(log), { recursive: true });
  const child = spawn(command, args, {
    env,
    stdio: ["inherit", log ? "pipe" : "inherit", "inherit"],
  });
  const output: Buffer[] = [];
  child.stdout?.on("data", (chunk: Buffer) => {
    process.stdout.write(chunk);
    output.push(chunk);
  });
  let interrupted: NodeJS.Signals | undefined;
  const forward = (signal: NodeJS.Signals) => {
    interrupted = signal;
    child.kill(signal);
  };
  process.on("SIGINT", forward);
  process.on("SIGTERM", forward);
  try {
    const [code, signal] = await once(child, "close");
    if (log) await writeFile(log, Buffer.concat(output));
    if (interrupted || signal || code !== 0)
      throw Error("process stopped with " + (interrupted ?? signal ?? code));
  } finally {
    process.off("SIGINT", forward);
    process.off("SIGTERM", forward);
  }
}

/** Validate the whole selection before building, then share one build across all walks. */
export async function runExamples(
  args: string[],
  env: NodeJS.ProcessEnv,
  execute = runStep,
) {
  if (args.length === 1 && args[0] === "--help")
    return (
      "npm run bench:examples -- [names...]\nOmit names for all examples. Choose from " +
      examples.join(", ")
    );
  const selected = new Set<Example>();
  for (const name of args.length ? args : examples) {
    const match = examples.find((example) => example === name);
    if (!match)
      throw Error(
        "Unknown example " + name + ". Choose from " + examples.join(", "),
      );
    if (selected.has(match)) throw Error("Duplicate example " + match);
    exampleMode(match, ["--measure"], env.DATTUM_URL);
    selected.add(match);
  }

  const steps: Step[] = [
    {
      name: "build",
      command: env.npm_execpath ? process.execPath : "npm",
      args: env.npm_execpath
        ? [env.npm_execpath, "run", "build"]
        : ["run", "build"],
      env,
    },
  ];
  for (const name of selected)
    steps.push({
      name,
      command: process.execPath,
      args: [
        "--import",
        "tsx",
        "apps/playground/check-" + name + ".ts",
        "--measure",
      ],
      env,
      log: env.DATTUM_OUTPUT
        ? join(env.DATTUM_OUTPUT, name + ".log")
        : undefined,
    });
  for (const [index, step] of steps.entries()) {
    try {
      await execute(step);
    } catch (error) {
      const skipped = steps.slice(index + 1).map((s) => s.name);
      const message = error instanceof Error ? error.message : String(error);
      throw Error(
        step.name +
          " failed with " +
          message +
          (skipped.length ? ". Skipped " + skipped.join(", ") : ""),
        { cause: error },
      );
    }
  }
}

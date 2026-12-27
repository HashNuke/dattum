import { runExamples } from "./example-runner.js";

try {
  const help = await runExamples(process.argv.slice(2), process.env);
  if (help) console.log(help);
} catch (error) {
  console.error(error instanceof Error ? error.message : String(error));
  process.exitCode = 1;
}

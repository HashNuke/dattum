/** Only these production walkthroughs include optional milestone measurements. */
export const examples = [
  "grid",
  "agents",
  "formulas",
  "filters",
  "formatting",
  "pivots",
  "collaboration",
] as const;
export type Example = (typeof examples)[number];

/** Reject typos before preview starts so a missing measurement cannot look successful. */
export function exampleMode(
  name: Example,
  args: string[],
  url: string | undefined,
) {
  if (args.length && (args.length !== 1 || args[0] !== "--measure"))
    throw new Error("Usage: check-" + name + ".ts [--measure]");
  if (url !== undefined && (name !== "grid" || !url))
    throw new Error("Only grid accepts a nonempty DATTUM_URL");
  return { measure: args.length === 1, url };
}

/** Resolve direct CLI and group-runner invocations the same way. */
export function startExample(name: Example) {
  const mode = exampleMode(name, process.argv.slice(2), process.env.DATTUM_URL);
  console.log(
    name,
    mode.measure ? "including measurements" : "correctness",
    mode.url ?? "local production preview",
  );
  return mode;
}

import { planFlat } from "./flat-run.js";
import { planAssertions } from "./assertion-run.js";
import { prepareLoads, replayLoads, type InputSuite } from "./load.js";
import { originals } from "./originals.js";
import { classify, summarizePairs } from "./source-summary.js";

/** Only native XLSX bytes are eligible for the product decoder. Never send
 * unsupported originals through a converter and credit that as a native load. */
export async function inspectSources(
  directory: string,
  suite: InputSuite,
  withAssertions = false,
  withCalc = false,
) {
  const name = suite.name;
  const saved = prepareLoads(suite);
  const inputs = originals(directory, suite);
  const plan = withAssertions ? planAssertions(suite, inputs) : undefined;
  const calc =
    withCalc && name === "libreoffice" ? planFlat(inputs) : undefined;
  const native =
    inputs?.flatMap(({ book, source, kind }) =>
      kind === "xlsx" ? [{ ...book, source }] : [],
    ) ?? [];
  const before = native.length
    ? await replayLoads({ ...suite, workbooks: native })
    : [];
  const after = await saved();
  let index = 0;
  const summary = summarizePairs(
    name,
    after.map((outcome, i) => {
      const kind = inputs?.[i].kind ?? "generated";
      return {
        kind,
        original: kind === "xlsx" ? classify(before[index++]) : "outside",
        saved: classify(outcome),
        noEligible: outcome.eligible === 0,
      };
    }),
  );
  return plan
    ? {
        ...summary,
        assertions: await plan(),
        ...(calc ? { flat: await calc() } : {}),
      }
    : summary;
}

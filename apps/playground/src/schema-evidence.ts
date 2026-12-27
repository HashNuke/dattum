import { xmlCheck } from "./compatibility";
import inventory from "./schema-summary.json";

/** Keep the choice stable on dialect changes, including examples that are
 * absent from one of the source archives. */
export const declarationNames = [
  ...new Set(
    [inventory.transitional, inventory.strict].flatMap((d) =>
      d.examples.map((e) => e.name),
    ),
  ),
].sort();

/** Select the exact source identities used by this one fixture check.
 * A new publication needs a new inspection, even under the same title. */
export function targetEvidence(choice: string, sources = inventory.sources) {
  function hash(part: number, publication: string) {
    return (
      sources.find(
        (s) =>
          s.part === part && s.edition === 5 && s.publication === publication,
      )?.sha256 ?? ""
    );
  }
  const input =
    choice === "strict"
      ? "XLSX Strict"
      : choice === "ecma"
        ? "XLSX Transitional"
        : "";
  return {
    ...xmlCheck,
    input,
    output: input,
    markupSource: input ? hash(choice === "strict" ? 1 : 4, "2016-12") : "",
    packageSource: hash(2, "2021-12"),
    edition:
      choice === "ecma"
        ? "ECMA-376 Part 4 (2016) and Part 2 (2021)"
        : choice === "strict"
          ? "ECMA-376 Part 1 (2016) and Part 2 (2021)"
          : "ISO/IEC 29500 Parts 1 and 4 (2026)",
  };
}

export interface Field {
  name: string;
  kind: string;
  ref?: string;
  type?: string;
  default?: string;
  fixed?: string;
  min?: string;
  max?: string;
  use?: string;
}

/** Show only explicit constraints. Parent choices and ancestor multiplicity
 * affect real cardinality and are available in the full development report. */
export function constraints(field: Partial<Field>) {
  return [
    field.use,
    field.min !== undefined ? "min " + field.min : "",
    field.max !== undefined ? "max " + field.max : "",
    field.default !== undefined ? "default " + field.default : "",
    field.fixed !== undefined ? "fixed " + field.fixed : "",
  ]
    .filter(Boolean)
    .join(" · ");
}

/** Evidence is pinned to one artifact. The edition was chosen by the validator,
 * and cannot be inferred just from the dialect found inside a workbook. */
export const xmlCheck = {
  input: "XLSX Transitional",
  output: "XLSX Transitional",
  edition: "ECMA-376 Part 4 (2016) and Part 2 (2021)",
  errata: "base publication",
  markupSource:
    "bd25da1109f73762356596918bf5ff8b74a1331642dba5f1c1d1dfc6bed34ecd",
  packageSource:
    "1d489dc491168ea1f9e9a59063acc8dd5f02b4ad1d21aa7ec19ba9a58d020c70",
  validator: "lxml XMLSchema 6.2.1",
  operation: "Seven XML parts",
  artifact: "db736ad6269592205e78dacb552176656bb89ec07f070b4315477f8f0834a014",
} as const;
type Evidence = Record<keyof typeof xmlCheck, string>;
export function matchesEvidence(record: Evidence, target: Evidence) {
  return (Object.keys(xmlCheck) as (keyof Evidence)[]).every(
    (key) => !!record[key] && record[key] === target[key],
  );
}

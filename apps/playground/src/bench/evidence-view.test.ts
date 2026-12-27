import { expect, it } from "vitest";
import {
  aggregate,
  unavailable,
  countCases,
  type Check,
} from "../../inventory/external/assertions";
import { summarizePairs } from "../../inventory/external/source-summary";
import { evidenceView } from "./evidence-view";

const item: Check = {
  source: "literal",
  array: "none",
  inputs: "same",
  formula: "same",
  literal: "exact",
  history: "type",
  excel: "exact",
  native: "unsupported",
  converted: "unsupported",
  convertedExcel: "unsupported",
};
it("keeps authored answers, saved observations and unavailable inputs separate for each route", () => {
  const poi = {
    ...summarizePairs("poi", []),
    assertions: aggregate([
      unavailable("xls", 11),
      {
        kind: "xlsx",
        extra: 2,
        buckets: countCases([
          item,
          { ...item, excel: "tolerance", native: "exact" },
          { ...item, excel: "type", native: "type" },
          { ...item, excel: "array", array: "multi", native: "array" },
        ]),
      },
    ]),
  };
  const test = {
    ...summarizePairs("ironcalc", []),
    assertions: aggregate([
      {
        kind: "xlsx",
        extra: 0,
        buckets: countCases([{ ...item, source: "cache", literal: "none" }]),
      },
    ]),
  };
  expect(evidenceView([poi, test], "excel")).toMatchObject({
    eligible: 16,
    available: 5,
    extra: 2,
    rows: [
      { name: "poi", exact: 1, close: 1, different: 1, unscored: 1 },
      { name: "ironcalc", exact: 1 },
    ],
    counts: { array: 1, type: 1 },
  });
  expect(evidenceView([poi], "native")).toMatchObject({
    available: 4,
    eligible: 15,
    rows: [{ exact: 1, close: 0, different: 1, unscored: 2 }],
    counts: { array: 1, unsupported: 1 },
  });
  expect(evidenceView([poi], "history").rows[0].different).toBe(4);
  expect(
    evidenceView([{ ...poi, assertions: undefined }], "excel").rows,
  ).toEqual([]);
});

it("looks at the same authored rows when both calculations disagree and separates interrupted inputs", () => {
  const data = {
    ...summarizePairs("poi", []),
    assertions: aggregate([
      unavailable("xlsx", 103, true),
      {
        kind: "xlsx",
        extra: 0,
        buckets: countCases([
          { ...item, excel: "type", inputs: "uncertain" },
          {
            ...item,
            excel: "value",
            native: "exact",
            converted: "exact",
            inputs: "changed",
            formula: "changed",
          },
          {
            ...item,
            excel: "error",
            native: "type",
            converted: "exact",
            inputs: "changed",
            formula: "changed",
          },
          {
            ...item,
            source: "missing",
            formula: "missing",
            inputs: "changed",
            native: "unverified",
            converted: "unverified",
            excel: "unverified",
          },
        ]),
      },
    ]),
  };
  for (const route of [
    "native",
    "history",
    "converted",
    "convertedExcel",
    "excel",
  ] as const) {
    const view = evidenceView([data], route);
    expect(view.counts.interrupted).toBe(103);
    expect(view.rows[0]).toMatchObject({
      uncertain: 1,
      unknown: 103,
      interrupted: 103,
      missingFormula: 1,
      unknownFormula: 103,
      differences: 3,
      nativeDisagreement: { agree: 1, differ: 1, unscored: 1 },
      copyDisagreement: { agree: 2, differ: 0, unscored: 1 },
    });
  }
});

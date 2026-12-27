import { expect, it } from "vitest";
import { summarizePairs } from "../../inventory/external/source-summary";
import { sourceView } from "./source-view";

it("keeps the matched Excel copies separate from converted and generated files", () => {
  const rows = [
    summarizePairs("gnumeric", [
      { kind: "xls", original: "outside", saved: "loaded", noEligible: false },
      {
        kind: "xlsx",
        original: "warnings",
        saved: "unsupported",
        noEligible: false,
      },
      {
        kind: "xlsx",
        original: "corrupt",
        saved: "restricted",
        noEligible: false,
      },
      {
        kind: "xlsx",
        original: "restricted-warnings",
        saved: "loaded",
        noEligible: true,
      },
    ]),
    summarizePairs("univer", [
      {
        kind: "generated",
        original: "outside",
        saved: "loaded",
        noEligible: true,
      },
    ]),
  ];
  const result = sourceView(rows, "");
  expect(result).toMatchObject({
    files: 5,
    noEligible: 2,
    copies: 4,
    originals: 3,
    opened: 2,
    paired: 2,
    onlyOriginal: 1,
    onlyCopy: 1,
  });
  expect(result.groups).toHaveLength(3);
  expect(sourceView(rows, "univer")).toMatchObject({
    files: 1,
    copies: 1,
    originals: 0,
    opened: 0,
    paired: 0,
    onlyOriginal: 0,
    onlyCopy: 0,
  });
  expect(sourceView(rows, "gnumeric").groups).toHaveLength(2);
});

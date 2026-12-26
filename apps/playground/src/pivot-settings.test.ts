import { expect, it } from "vitest";
import { initialPivot, choiceLabels } from "./pivot-settings";
const field = (label: string, type: "number" | "text" = "text") => ({
  label,
  type,
});
it("suggests the sample amount and keeps two independent dimensions", () => {
  expect(
    initialPivot([
      field("Region"),
      field("Product"),
      field("Units", "number"),
      field("Amount", "number"),
      field("With tax", "number"),
    ]),
  ).toEqual({
    row: "Region",
    column: "Product",
    value: "Amount",
    aggregate: "sum",
  });
  expect(
    initialPivot([field("Price", "number"), field("Product"), field("Day")]),
  ).toEqual({
    row: "Product",
    column: "Day",
    value: "Price",
    aggregate: "sum",
  });
  expect(initialPivot([field("A"), field("B"), field("C")])).toEqual({
    row: "A",
    column: "B",
    value: "C",
    aggregate: "count",
  });
});
it("distinguishes raw typed values when browser whitespace collapses or displayed totals coincide", () => {
  expect(choiceLabels(["A  B", "A B", "Spot"], String)).toEqual([
    "1 · A B",
    "2 · A B",
    "3 · Spot",
  ]);
  expect(choiceLabels([0.11, 0.12], () => "0")).toEqual([
    "1 · 0 (0.11)",
    "2 · 0 (0.12)",
  ]);
  expect(choiceLabels(["Tea", "Juice"], String)).toEqual(["Tea", "Juice"]);
});

import { expect, it } from "vitest";
import { planSharedStrings } from "./src/shared-plan.js";
import { PreservationIssue } from "./src/preserve-xml.js";

it.each([
  ["unchanged order", ["Tea", "Coffee", "Cocoa", "Water"], [0, 1, 2, 3]],
  [
    "split",
    ["Latte", "Coffee", "Tea", "Cocoa", "Water"],
    [0, 1, 2, 3, "Latte"],
  ],
  ["single hole", ["Coffee", "Cocoa", "Water"], [0, 3, 2]],
  ["two holes", ["Cocoa", "Water"], [3, 2]],
  ["new item before moves", ["Water", "Milk", "Cocoa"], ["Milk", 3, 2]],
  [
    "fill before append",
    ["Water", "Milk", "Lime", "Cocoa", "Juice"],
    ["Milk", "Lime", 2, 3, "Juice"],
  ],
  ["all new", ["One", "Two", "Three"], ["One", "Two", "Three"]],
  ["tail removed", ["Tea", "Coffee"], [0, 1]],
  ["remaining last", ["Water"], [3]],
  ["exact identity", ["coffee", "Coffee", "Å", "Å"], [0, "coffee", "Å", "Å"]],
] as const)(
  "assigns %s without renumbering surviving entries unnecessarily",
  (_name, labels, expected) => {
    const original = Object.freeze(["Coffee", "Tea", "Cocoa", "Water"]);
    const wanted = new Set(labels);
    const { slots, positions } = planSharedStrings(original, wanted);
    expect(slots).toEqual(expected);
    expect(positions.size).toBe(wanted.size);
    for (const [index, entry] of expected.entries())
      expect(
        positions.get(typeof entry === "number" ? original[entry] : entry),
      ).toBe(index);
    expect(planSharedStrings(original, wanted)).toEqual({ slots, positions });
  },
);
it("rejects ambiguous duplicate source strings even if both would be removed", () => {
  expect(() =>
    planSharedStrings(["Coffee", "Coffee"], new Set(["Milk"])),
  ).toThrow(PreservationIssue);
});
it("assigns every subset and possible order of four old and two new labels", () => {
  const old = ["A", "B", "C", "D"];
  function check(prefix: string[], rest: string[]) {
    const labels = new Set(prefix);
    const { slots, positions } = planSharedStrings(old, labels);
    expect(slots.length).toBe(labels.size);
    expect(positions.size).toBe(labels.size);
    const actual = slots.map((s) => (typeof s === "number" ? old[s] : s));
    expect(new Set(actual)).toEqual(labels);
    for (const name of labels) {
      const n = positions.get(name)!;
      expect(actual[n]).toBe(name);
      const original = old.indexOf(name);
      if (original !== -1 && original < labels.size) expect(n).toBe(original);
    }
    for (const name of rest)
      check(
        [...prefix, name],
        rest.filter((s) => s !== name),
      );
  }
  check([], old.concat("E", "F"));
});

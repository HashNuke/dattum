import { expect, it } from "vitest";
import { exampleMode, examples } from "./example-mode";

it("requires an explicit measurement flag for every example", () => {
  for (const name of examples) {
    expect(exampleMode(name, [], undefined).measure).toBe(false);
    expect(exampleMode(name, ["--measure"], undefined).measure).toBe(true);
    for (const args of [["--measur"], ["--measure", "--measure"], ["grid"]]) {
      expect(() => exampleMode(name, args, undefined)).toThrow(/--measure/);
    }
  }
});

it("uses the external URL for the grid alone", () => {
  const url = "https://example.org/";
  expect(exampleMode("grid", [], url).url).toBe(url);
  expect(() => exampleMode("agents", ["--measure"], url)).toThrow(/DATTUM_URL/);
});

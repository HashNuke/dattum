import { expect, it, vi } from "vitest";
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

// Stop at the preview boundary. None of these tests needs a browser or a large fixture.
vi.mock("vite", () => ({
  preview: () => {
    throw Error("preview started");
  },
}));
vi.mock("playwright", () => ({ chromium: {} }));
it.each(examples)(
  "rejects an accidental %s timing flag before launching preview",
  async (name) => {
    const argv = process.argv;
    try {
      process.argv = [argv[0], argv[1], "--measur"];
      await expect(import(`./check-${name}.ts`)).rejects.toThrow(/--measure/);
    } finally {
      process.argv = argv;
    }
  },
);

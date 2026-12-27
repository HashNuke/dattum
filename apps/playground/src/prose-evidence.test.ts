import { expect, it } from "vitest";
import sources from "../inventory/prose/pdf.json";
import catalog from "../inventory/prose/review.json";
import { exampleFor, reviewFor, sections, volumeFor } from "./prose-evidence";

it("requires the matching document and archive, without borrowing Part 3 review", () => {
  expect(volumeFor(2)?.pages).toBe(95);
  expect(volumeFor(4)?.pages).toBe(1553);
  expect(volumeFor(0)).toBeUndefined();
  expect(volumeFor(3, sources.slice(0, 2))).toBeUndefined();
  expect(volumeFor(3, sources.concat(sources[2]))).toBeUndefined();
  for (const field of ["archiveSha256", "pdfSha256"] as const) {
    const changed = sources.map((s) =>
      s.part === 3 ? { ...s, [field]: "f".repeat(64) } : s,
    );
    expect(volumeFor(3, changed)).toBeUndefined();
    expect(reviewFor(3, "9.4", changed)).toBeUndefined();
  }
  expect(reviewFor(2, "9.4")).toBeUndefined();
  expect(reviewFor(3, "missing")).toBeUndefined();
});

it("retains printed order and separates a deferred case from a passed validation", () => {
  expect(sections.map((s) => s.ref)).toHaveLength(48);
  expect(sections.slice(0, 4).map((s) => s.ref)).toEqual([
    "Foreword",
    "Introduction",
    "1",
    "2",
  ]);
  expect(
    sections
      .flatMap((s) => s.cases)
      .map((i) => i.key)
      .sort(),
  ).toEqual(catalog.rules.map((i) => i.key));
  expect(reviewFor(3, "9.4")).toMatchObject({ page: 27, kind: "normative" });
  const selected = reviewFor(3, "9.4")!.cases;
  expect(selected).toHaveLength(11);
  expect(selected[6]).toMatchObject({
    key: "MCE-050",
    status: "deferred",
    from: [28, 3],
    stage: "B2c",
  });
  expect(reviewFor(3, "A.2.7")).toMatchObject({
    page: 39,
    kind: "informative",
    cases: [],
  });
});

it("keeps the original review separate from current Part 3 reader examples", () => {
  const cases = sections.flatMap((s) => s.cases);
  expect(cases).toHaveLength(55);
  expect(cases.every((c) => c.status === "deferred")).toBe(true);
  for (const [key, status] of [
    ["MCE-002", "deferred"],
    ["MCE-011", "review"],
    ["MCE-026", "limited"],
    ["MCE-044", "paired"],
    ["MCE-050", "paired"],
    ["MCE-052", "limited"],
    ["MCE-055", "policy"],
  ])
    expect(cases.find((c) => c.key === key)?.example?.status, key).toBe(status);
  expect(cases.every((c) => c.example)).toBe(true);
});

it("withholds reader examples when PDF or extraction identity changes", () => {
  for (const field of ["pdfSha256", "textSha256"] as const) {
    expect(
      exampleFor("MCE-050", { ...catalog, [field]: "e".repeat(64) }),
    ).toBeUndefined();
  }
  expect(exampleFor("MCE-056", catalog)).toBeUndefined();
});

it("links each executable example by key and separates reader tests from reference review", () => {
  const cases = sections.flatMap((s) => s.cases);
  const links = cases.filter((c) => c.example?.command);
  expect(links).toHaveLength(52);
  for (const { key, example } of links)
    expect(example?.command).toEqual(
      "npm test -- apps/playground/inventory/prose/reader.test.ts -t " + key,
    );
  expect(exampleFor("MCE-002")?.command).toBeUndefined();
  expect(exampleFor("MCE-011")?.command).toBeUndefined();
  expect(exampleFor("MCE-031")?.command).toBeUndefined();
  expect(exampleFor("MCE-052")?.note).toContain("original download");
  expect(exampleFor("MCE-055")?.label).toBe("Dattum policy");
});

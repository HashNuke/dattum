import { expect, it } from "vitest";
import sources from "../inventory/prose/pdf.json";
import catalog from "../inventory/prose/review.json";
import { reviewFor, sections, volumeFor } from "./prose-evidence";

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

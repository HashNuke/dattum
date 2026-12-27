import { expect, it } from "vitest";
import { renderToStaticMarkup } from "react-dom/server";
import { CompatibilityReview } from "./CompatibilityReview";

const part = {
  index: 6,
  root: "worksheet",
  choices: 1,
  fallbacks: 1,
  noSelection: 0,
  skippedBranches: 3,
  ignoredAttributes: 0,
  ignoredElements: 0,
  promoted: 0,
  extensions: 0,
  blocksCopy: true,
};
const metadata = {
  ...part,
  index: 2,
  root: "workbook",
  choices: 0,
  fallbacks: 0,
  skippedBranches: 0,
  extensions: 1,
  blocksCopy: false,
};

it("explains alternate values before the reader opens the technical counts", () => {
  const text = renderToStaticMarkup(
    <CompatibilityReview
      report={{ partCount: 1, truncated: false, parts: [part] }}
    />,
  );
  expect(text).toContain("Another app may show different cell values.");
  expect(text.indexOf("Another app")).toBeLessThan(text.indexOf("<details"));
  expect(text).toContain("Compatibility details · 1 part");
  expect(text).toContain("Worksheet · part 7");
  expect(text).toContain("Used 1 supported version");
  expect(text).toContain("Used 1 fallback");
  expect(text).toContain("Skipped 3 alternatives");
  expect(text).not.toContain(" 0 ");
});

it("distinguishes workbook settings from blocked edits and surfaces a truncated list", () => {
  const only = renderToStaticMarkup(
    <CompatibilityReview
      report={{ partCount: 1, truncated: false, parts: [metadata] }}
    />,
  );
  expect(only).toContain("Workbook · part 3");
  expect(only).toContain("1 extension stays in the original");
  expect(only).not.toMatch(/different cell values|prevents/);
  const text = renderToStaticMarkup(
    <CompatibilityReview
      report={{
        partCount: 131,
        truncated: true,
        parts: [
          metadata,
          {
            ...part,
            root: "Relationships",
            noSelection: 2,
            ignoredElements: 2,
            ignoredAttributes: 3,
            promoted: 4,
          },
        ],
      }}
    />,
  );
  expect(text).toContain("Compatibility details · 131 parts");
  expect(text).toContain("Showing 2 of 131 affected parts");
  expect(text).toContain("File links · part 7");
  expect(text).toContain("2 groups had no usable version");
  expect(text).toContain("Skipped 2 sections");
  expect(text).toContain("Skipped 3 attributes");
  expect(text).toContain("Read the contents of 4 optional sections");
  expect(text).toContain("This part prevents an edited download.");
});

it("distinguishes an optional Office group from unreadable cell alternatives", () => {
  function one(blocksCopy: boolean) {
    return renderToStaticMarkup(
      <CompatibilityReview
        report={{
          partCount: 1,
          truncated: false,
          parts: [
            {
              ...metadata,
              noSelection: 1,
              skippedBranches: 1,
              ignoredElements: 1,
              ignoredAttributes: 1,
              blocksCopy,
            },
          ],
        }}
      />,
    );
  }
  expect(one(false)).toContain("Skipped 1 optional group");
  expect(one(false)).not.toMatch(/no usable version|different cell values/);
  expect(one(true)).toContain("1 group had no usable version");
  expect(one(true)).toContain("Another app may show different cell values");
});

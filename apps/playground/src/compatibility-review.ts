import type { XlsxCompatibility, XlsxCompatibilityPart } from "@dattam/xlsx";

const labels = new Map([
  ["worksheet", "Worksheet"],
  ["workbook", "Workbook"],
  ["Relationships", "File links"],
  ["styleSheet", "Formatting"],
  ["sst", "Shared text"],
  ["table", "Table"],
  ["pivotTableDefinition", "PivotTable"],
  ["pivotCacheDefinition", "PivotTable source"],
  ["pivotCacheRecords", "PivotTable records"],
]);

function describe(part: XlsxCompatibilityPart) {
  const messages: string[] = [];
  function add(count: number, one: string, many: string) {
    if (count) messages.push(count === 1 ? one : many);
  }
  const {
    choices,
    fallbacks,
    skippedBranches,
    noSelection,
    ignoredElements,
    ignoredAttributes,
    promoted,
    extensions,
  } = part;
  add(
    choices,
    "Used 1 supported version",
    "Used " + choices + " supported versions",
  );
  add(fallbacks, "Used 1 fallback", "Used " + fallbacks + " fallbacks");
  add(
    noSelection,
    part.blocksCopy
      ? "1 group had no usable version"
      : "Skipped 1 optional group",
    part.blocksCopy
      ? noSelection + " groups had no usable version"
      : "Skipped " + noSelection + " optional groups",
  );
  add(
    skippedBranches,
    "Skipped 1 alternative",
    "Skipped " + skippedBranches + " alternatives",
  );
  add(
    ignoredElements,
    "Skipped 1 section",
    "Skipped " + ignoredElements + " sections",
  );
  add(
    ignoredAttributes,
    "Skipped 1 attribute",
    "Skipped " + ignoredAttributes + " attributes",
  );
  add(
    promoted,
    "Read the contents of 1 optional section",
    "Read the contents of " + promoted + " optional sections",
  );
  add(
    extensions,
    "1 extension stays in the original",
    extensions + " extensions stay in the original",
  );
  if (part.blocksCopy) messages.push("This part prevents an edited download.");
  return {
    id: part.index,
    title:
      (labels.get(part.root) ?? "File content") + " · part " + (part.index + 1),
    messages,
  };
}

/** Keep original part numbers stable across both views and subsequent edits.
 * Only the codec's full blocked list can authorize an edited download. */
export function compatibilityReview(report: XlsxCompatibility) {
  const { parts, partCount, truncated } = report;
  return {
    summary:
      "Compatibility details · " +
      partCount +
      (partCount === 1 ? " part" : " parts"),
    differentValues: parts.some((p) => p.blocksCopy),
    limit: truncated
      ? "Showing " +
        parts.length +
        " of " +
        partCount +
        " affected parts. All parts count toward download restrictions."
      : undefined,
    details: parts.map(describe),
  };
}

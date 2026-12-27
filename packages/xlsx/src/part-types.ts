/** A package-local relationship followed while decoding a workbook.
 * Owner and relationship identifier form a pair, since IDs are file-local.
 * Names refer to ZIP entries and must never be treated as host paths or URLs. */
export type XlsxObservedPart = Readonly<{
  /** Package-local source part name, or the empty string for the package root. */
  owner: string;
  /** Relationship identifier within this owner. */
  id: string;
  /** Actual ZIP entry name for the resolved target. */
  path: string;
  /** Full relationship type URI as declared in the relationships part. */
  type: string;
  /** Effective MIME type after resolving overrides and defaults. */
  contentType: string;
}>;

/** One consumed XML part whose alternate content, ignored names or opaque
 * extensions affected the reader. Each part is counted once even on rescan.
 * Counts describe the chosen projection. They do not measure feature fidelity. */
export type XlsxCompatibilityPart = Readonly<{
  /** Zero-based part index in inspectXlsx for these exact original bytes. */
  index: number;
  /** Expected XML root of the consumed part, such as worksheet or Relationships. */
  root: string;
  /** Removed subtree roots. Descendants inside them do not count again. */
  ignoredElements: number;
  /** Ignorable attributes removed from retained ordinary elements. */
  ignoredAttributes: number;
  /** Removed wrappers whose child content was processed. */
  promoted: number;
  /** Opaque extLst elements. Contents are available only in the original ZIP. */
  extensions: number;
  /** Selected Choice branches, including empty selections. */
  choices: number;
  /** Selected Fallback branches, including empty selections. */
  fallbacks: number;
  /** Alternative groups with no eligible branch. */
  noSelection: number;
  /** Direct Choice and Fallback branches skipped in processed groups. */
  skippedBranches: number;
  /** Whether this part's compatibility decisions prevent a data-only copy.
   * False can still mean lost layout, Office revision IDs or the original
   * location. Display warnings and check the whole import's blocked list
   * before offering a confirmed download. */
  blocksCopy: boolean;
}>;

/** Compatibility decisions in archive order. Absent when the reader made
 * none. Unread parts and the contents of opaque subtrees are outside scope.
 * Compare only reports for identical original bytes. */
export type XlsxCompatibility = Readonly<{
  /** Total affected parts, including any omitted from the detail list. */
  partCount: number;
  /** True when more than 128 parts are affected. Export checks still cover all. */
  truncated: boolean;
  /** First 128 affected parts, identified without copying user text or URIs. */
  parts: readonly XlsxCompatibilityPart[];
}>;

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

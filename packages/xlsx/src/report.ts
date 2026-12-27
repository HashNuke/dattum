import type { XlsxDialect } from "./index.js";

/** A source part index or the package root, which has no payload of its own. */
export type XlsxOwner = number | "package";
/** A recognized package role. An opaque part was indexed without interpreting its payload. */
export type XlsxPartRole =
  | "manifest"
  | "directory"
  | "relationships"
  | "signature"
  | "workbook"
  | "worksheet"
  | "styles"
  | "sharedStrings"
  | "table"
  | "pivotTable"
  | "pivotCacheDefinition"
  | "pivotCacheRecords"
  | "opaque";
/** A physical item in the source ZIP. Names are package labels, never local file paths. */
export type XlsxPart = Readonly<{
  /** Zero-based index within this report only. */
  index: number;
  /** Exact ZIP item name. Treat it as untrusted display text. */
  name: string;
  /** Effective media type without parameters. The manifest and directories have none. */
  mediaType: string | null;
  /** Size of this item's payload in the archive, excluding ZIP headers. */
  compressedBytes: number;
  /** Number of bytes before XML decoding, after decompression. */
  bytes: number;
  /** Lowercase SHA-256 of the uncompressed payload, including any BOM. */
  sha256: string;
  /** Role inferred from the package, independently of worksheet decoding. */
  role: XlsxPartRole;
  /** Owner of a relationship stream. Other items have no owner. */
  owner: XlsxOwner | null;
  /** Reachable from the package root, or null for directories and unresolved graphs. */
  reachable: boolean | null;
}>;

export const kinds = [
  "other",
  "officeDocument",
  "worksheet",
  "styles",
  "sharedStrings",
  "table",
  "pivotTable",
  "pivotCacheDefinition",
  "pivotCacheRecords",
  "theme",
  "drawing",
  "comments",
  "chart",
  "image",
  "hyperlink",
  "signature",
  "metadata",
] as const;
/** A directed connection. The owner and id together identify a relationship. */
export type XlsxConnection = Readonly<{
  /** Owner index within this report, or the package root. */
  owner: XlsxOwner;
  /** Relationship ID within this owner. */
  id: string;
  /** Recognized category. An unknown type URI is omitted. */
  kind: (typeof kinds)[number];
  /** Part index within this report or a marker without an external destination. */
  target: number | "external";
}>;

/** Physical ZIP64 use in one validated archive, independent of worksheet
 * dialect and of whether its package relationships could be indexed. */
export type XlsxZip64 = Readonly<{
  /** True when a single-disk ZIP64 version 1 end record was used. */
  directory: boolean;
  /** Number of ZIP entries using extended header values. Includes directory
   * entries. Two extended headers on the same entry count once. Unused
   * padding left by a seekable writer does not count. */
  entries: number;
}>;

/** Indexed package relationships, or a physical inventory with a diagnostic.
 * A complete index makes no claim about worksheet content or conformance. */
export type XlsxInspection = Readonly<{
  /** A partial report has no relationship index. */
  status: "indexed" | "partial";
  /** Package-level diagnosis, present only for a partial report. */
  issue?: Readonly<{
    code: "conflict" | "corrupt" | "limit" | "protected" | "unsupported";
    error: string;
  }>;
  /** SHA-256 of the original archive. It identifies bytes without certifying authenticity. */
  sourceSha256: string;
  /** New reports include this observation. Older reports may omit it.
   * An ordinary ZIP32 archive has directory false and entries zero. */
  zip64?: XlsxZip64;
  /** Dialect of the root officeDocument relationship when indexed. */
  dialect: XlsxDialect | null;
  /** Structural evidence only. Null means the graph is unresolved. */
  hasSignature: boolean | null;
  /** Physical ZIP entries in central directory order. */
  parts: readonly XlsxPart[];
  /** Total number of relationships, including inert external markers. */
  linkCount: number;
  /** Count connections without materializing a list. Invalid owners throw RangeError. */
  connectionCount: (
    owner: XlsxOwner,
    direction: "incoming" | "outgoing",
  ) => number;
  /** Read up to 40 connections starting at zero-based offset 0 by default.
   * @throws RangeError for invalid owners, negative offsets or limits outside 1–40. */
  connections: (
    owner: XlsxOwner,
    direction: "incoming" | "outgoing",
    offset?: number,
    limit?: number,
  ) => readonly XlsxConnection[];
}>;
type Columns = { indices: Uint32Array; starts: Uint32Array };
/** Transfer graph indexes as columns. Only a requested page becomes public objects. */
export type ReportData = Omit<
  XlsxInspection,
  "linkCount" | "connections" | "connectionCount"
> & {
  owners: Uint16Array;
  targets: Uint16Array;
  categories: Uint8Array;
  ids: string[];
  incoming: Columns;
  outgoing: Columns;
};

export function readReport(data: ReportData): XlsxInspection {
  const { owners, targets, categories, ids, incoming, outgoing, ...info } =
    data;
  const parts = Object.freeze(info.parts.map((part) => Object.freeze(part)));
  const special = parts.length;
  function rows(owner: XlsxOwner, direction: "incoming" | "outgoing") {
    const i = owner === "package" ? special : owner;
    if (!Number.isInteger(i) || i < 0 || (owner !== "package" && i >= special))
      throw new RangeError("Invalid source part");
    if (direction !== "incoming" && direction !== "outgoing")
      throw new RangeError("Invalid direction");
    const { indices, starts } = direction === "incoming" ? incoming : outgoing;
    return { indices, start: starts[i], count: starts[i + 1] - starts[i] };
  }
  // Preserve the absence of ZIP evidence on reports from older workers.
  if (info.zip64) Object.freeze(info.zip64);
  return Object.freeze<XlsxInspection>({
    ...info,
    issue: info.issue && Object.freeze(info.issue),
    parts,
    linkCount: ids.length,
    connectionCount: (owner, direction) => rows(owner, direction).count,
    connections(owner, direction, offset = 0, limit = 40) {
      if (
        !Number.isSafeInteger(offset) ||
        offset < 0 ||
        !Number.isInteger(limit) ||
        limit < 1 ||
        limit > 40
      )
        throw new RangeError("Invalid page");
      const { indices, start, count } = rows(owner, direction);
      const page: XlsxConnection[] = [];
      for (let pos = offset; pos < Math.min(count, offset + limit); pos++) {
        const n = indices[start + pos];
        page.push(
          Object.freeze({
            id: ids[n],
            kind: kinds[categories[n]],
            owner: owners[n] === special ? "package" : owners[n],
            target: targets[n] === special ? "external" : targets[n],
          }),
        );
      }
      return Object.freeze(page);
    },
  });
}

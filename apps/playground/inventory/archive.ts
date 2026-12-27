import { createHash } from "node:crypto";
import { unzipSync } from "fflate";
import { readSchema, type Schema } from "./schema.js";

export type ArchivePin = {
  part: number;
  sha256: string;
  archive?: string;
  schemas: number;
  nodes: number;
  counts: string;
};

export function fingerprint(bytes: Uint8Array | string) {
  return createHash("sha256").update(bytes).digest("hex");
}

/** Compare a compact digest of independently counted schema names and
 * the five original declaration categories. Include references in counts. */
export function countDigest(files: Schema[]) {
  const categories = [
    "element",
    "attribute",
    "simpleType",
    "complexType",
    "enumeration",
  ];
  const counts = files.map((file) => [
    file.file,
    ...categories.map(
      (kind) => file.nodes.filter((n) => n.kind === kind).length,
    ),
  ]);
  return fingerprint(JSON.stringify(counts));
}

/** Only trusted, hash-pinned standards archives may reach this synchronous
 * development tool. User documents always go through the bounded codec. */
export function inspectArchive(bytes: Uint8Array, pin: ArchivePin) {
  if (fingerprint(bytes) !== pin.sha256)
    throw Error("SHA-256 mismatch for ECMA-376 Part " + pin.part);
  const archives = unzipSync(bytes, {
    filter: (entry) =>
      entry.name.endsWith("XMLSchema.zip") || entry.name.includes("XMLSchema-"),
  });
  const keys = Object.keys(archives);
  if (
    keys.length !== Number(!!pin.archive) ||
    (pin.archive && keys[0] !== pin.archive)
  )
    throw Error("Unexpected schema archive in Part " + pin.part);
  const source = pin.archive
    ? unzipSync(archives[pin.archive], {
        filter: (entry) => entry.name.endsWith(".xsd"),
      })
    : {};
  const files = Object.keys(source)
    .sort()
    .map((file) =>
      readSchema(
        { part: pin.part, sha256: pin.sha256, file },
        new TextDecoder("utf-8", { fatal: true }).decode(source[file]),
      ),
    );
  if (
    files.length !== pin.schemas ||
    files.reduce((sum, f) => sum + f.nodes.length, 0) !== pin.nodes ||
    countDigest(files) !== pin.counts
  )
    throw Error("Independent inventory differs for Part " + pin.part);
  return files;
}

import { sha256 } from "@noble/hashes/sha2.js";
import { bytesToHex } from "@noble/hashes/utils.js";
import { openArchive } from "./archive.js";
import { inputFailure } from "./input-issue.js";
import { openPackage, signatureLinks } from "./opc.js";
import { asciiLower } from "./part-name.js";
import {
  kinds,
  type ReportData,
  type XlsxPartRole,
  type XlsxConnection,
} from "./report.js";
import { pkgNS } from "./xml.js";

const digest = (bytes: Uint8Array) => bytesToHex(sha256(bytes));
const markup = "application/vnd.openxmlformats-officedocument.spreadsheetml.";
const roles: ReadonlyMap<string, XlsxPartRole> = new Map(
  (
    [
      "workbook",
      "worksheet",
      "styles",
      "sharedStrings",
      "table",
      "pivotTable",
      "pivotCacheDefinition",
      "pivotCacheRecords",
    ] as const
  ).map((role) => [
    markup + (role === "workbook" ? "sheet.main" : role.toLowerCase()) + "+xml",
    role,
  ]),
);

function kind(type: string, ns: string): XlsxConnection["kind"] {
  if (signatureLinks.has(type)) return "signature";
  if (
    type === pkgNS + "/metadata/core-properties" ||
    type === ns + "/extended-properties"
  )
    return "metadata";
  if (!type.startsWith(ns + "/")) return "other";
  const value = type.slice(ns.length + 1);
  if (value === "signature" || value === "metadata") return "other";
  return kinds.find((k) => k === value) ?? "other";
}

// Place indexes for each owner in consecutive runs. The extra slot represents
// the package as a source, and external targets have no corresponding part.
function group(slots: Uint16Array, size: number, external: boolean) {
  const starts = new Uint32Array(size + 2);
  for (const id of slots) if (!external || id !== size) starts[id + 1]++;
  for (let i = 1; i < starts.length; i++) starts[i] += starts[i - 1];
  const at = starts.slice(),
    indices = new Uint32Array(starts[size + 1]);
  for (let i = 0; i < slots.length; i++) {
    const id = slots[i];
    if (!external || id !== size) indices[at[id]++] = i;
  }
  return { indices, starts };
}

type Package = ReturnType<typeof openPackage>;
function connections(pkg: Package | undefined, names: Map<string, number>) {
  const count = pkg
    ? [...pkg.links.values()].reduce((n, g) => n + g.size, pkg.external.length)
    : 0;
  const owners = new Uint16Array(count),
    targets = new Uint16Array(count),
    categories = new Uint8Array(count),
    ids: string[] = [];
  const root = names.size;
  function add(
    owner: string,
    id: string,
    value: XlsxConnection["kind"],
    target: number,
  ) {
    const i = ids.length;
    owners[i] = owner ? names.get(owner)! : root;
    targets[i] = target;
    categories[i] = kinds.indexOf(value);
    ids.push(id);
  }
  if (pkg) {
    for (const [owner, links] of pkg.links) {
      for (const link of links.values())
        add(
          owner,
          link.id,
          kind(link.type, pkg.profile.relNS),
          names.get(link.path)!,
        );
    }
    for (const link of pkg.external)
      add(link.owner, link.id, "hyperlink", root);
  }
  return {
    owners,
    targets,
    categories,
    ids,
    incoming: group(targets, root, true),
    outgoing: group(owners, root, false),
  };
}

function reachable(edges: ReturnType<typeof connections>, size: number) {
  const seen = new Uint8Array(size + 1),
    queue = [size];
  seen[size] = 1;
  const { indices, starts } = edges.outgoing;
  for (let pos = 0; pos < queue.length; pos++) {
    const owner = queue[pos];
    for (let i = starts[owner]; i < starts[owner + 1]; i++) {
      const next = edges.targets[indices[i]];
      if (!seen[next]) {
        seen[next] = 1;
        queue.push(next);
      }
    }
  }
  return seen;
}

/** Index the original local payload without materializing a spreadsheet.
 * Only a fully validated archive can produce even a partial inventory. */
export async function makeInventory(
  bytes: Uint8Array<ArrayBuffer>,
): Promise<ReportData> {
  const { parts: items, entries, zip64 } = await openArchive(bytes);
  const names = new Map([...items.keys()].map((name, i) => [name, i]));
  let pkg: Package | undefined, issue: ReportData["issue"];
  try {
    pkg = openPackage(items);
  } catch (error) {
    issue = inputFailure(error);
  }
  const edges = connections(pkg, names);
  const seen = reachable(edges, names.size);
  const parts: ReportData["parts"][number][] = [];
  for (const [name, index] of names) {
    const data = items.get(name)!;
    const source = pkg?.relationshipOwners.get(name);
    const owner =
      source === undefined
        ? null
        : source === ""
          ? "package"
          : names.get(source)!;
    const directory = name.endsWith("/"),
      manifest = name === "[Content_Types].xml";
    const mime = pkg?.types.get(name);
    const mediaType = mime ? asciiLower(mime.split(";", 1)[0].trim()) : null;
    const role: XlsxPartRole = directory
      ? "directory"
      : manifest
        ? "manifest"
        : owner !== null
          ? "relationships"
          : pkg?.signatureParts.has(name)
            ? "signature"
            : (roles.get(mediaType ?? "") ?? "opaque");
    const from =
      owner === null ? index : owner === "package" ? names.size : owner;
    parts.push({
      index,
      name,
      role,
      mediaType,
      sha256: digest(data),
      owner,
      reachable: !pkg || directory ? null : manifest || !!seen[from],
      compressedBytes: entries[index].length,
      bytes: data.length,
    });
  }
  return {
    ...edges,
    parts,
    status: pkg ? "indexed" : "partial",
    issue,
    sourceSha256: digest(bytes),
    zip64,
    dialect: pkg?.profile.dialect ?? null,
    hasSignature: pkg ? pkg.signatureParts.size > 0 : null,
  };
}

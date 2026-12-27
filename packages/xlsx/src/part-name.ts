import { InputIssue } from "./input-issue.js";
/** ECMA-376 Part 2 §6.2.2 compares only ASCII letters case insensitively.
 * Folding the full Unicode string would conflate distinct IRI segments. */
export function asciiLower(value: string) {
  return value.replace(/[A-Z]/g, (c) => c.toLowerCase());
}

function invalid(): never {
  throw Error("Invalid package part name");
}

/** Decode the UTF-8 bytes from ZIP mapping once. Leave escaped ASCII
 * punctuation (including %25) encoded, so it cannot change path structure. */
function segment(input: string) {
  if (!input || input.endsWith(".")) invalid();
  const decoded = input.replace(/(?:%[89a-f][0-9a-f])+/gi, (run) => {
    try {
      return decodeURIComponent(run);
    } catch {
      return invalid();
    }
  });
  // RFC 3987 ucschar excludes private-use planes, noncharacters at
  // the end of each plane, and the reserved first page of plane 14.
  if (
    /[^a-zA-Z0-9._~!$&'()*+,;=@%\u00a0-\ud7ff\uf900-\ufdcf\ufdf0-\uffef\u{10000}-\u{dfffd}\u{e1000}-\u{efffd}-]/u.test(
      decoded,
    ) ||
    Array.from(decoded).some((c) => (c.codePointAt(0)! & 0xffff) > 0xfffd)
  )
    invalid();
  for (let i = decoded.indexOf("%"); i >= 0; i = decoded.indexOf("%", i + 3)) {
    const hex = decoded.slice(i + 1, i + 3);
    if (
      !/^[0-7][\da-f]$/i.test(hex) ||
      /[\w.~/\\-]/.test(String.fromCharCode(parseInt(hex, 16)))
    )
      invalid();
  }
  return decoded;
}

const key = (path: string) =>
  asciiLower(path.split("/").map(segment).join("/"));
const relationship = /^(.*\/)?_rels\/([^/]*)\.rels$/s;

export function relationshipPath(owner: string) {
  const at = owner.lastIndexOf("/") + 1;
  return owner.slice(0, at) + "_rels/" + owner.slice(at) + ".rels";
}

/** Build the logical-to-physical index once. Files live only in the ZIP.
 * An owner or a target is never resolved using a host URL or filesystem. */
export function indexNames(paths: Iterable<string>) {
  const entries = new Map<string, string>();
  for (const file of paths) {
    if (file === "[Content_Types].xml" || file.endsWith("/")) continue;
    if (/\/\[\d+\]\.(?:last\.)?piece$/i.test(file))
      throw new InputIssue(
        "unsupported",
        "Interleaved package streams are unsupported",
      );
    const k = key(file);
    if (entries.has(k))
      throw new InputIssue("conflict", "Duplicate package part");
    entries.set(k, file);
  }
  for (const name of entries.keys()) {
    for (let i = name.indexOf("/"); i >= 0; i = name.indexOf("/", i + 1))
      if (entries.has(name.slice(0, i)))
        throw Error("Ambiguous package part prefix");
  }
  return {
    entry: (name: string) => entries.get(key(name)),
    owner(file: string) {
      const k = key(file);
      if (k === "_rels/.rels") return "";
      const match = relationship.exec(k);
      if (!match) return undefined;
      const name = (match[1] ?? "") + match[2];
      if (relationship.test(name)) invalid();
      const part = entries.get(name);
      if (!part) throw Error("Missing relationship owner part");
      return part;
    },
    resolve(owner: string, target: string) {
      const absolute = target.startsWith("/");
      const at =
        absolute || !owner ? [] : owner.split("/").slice(0, -1).map(segment);
      const pieces = (absolute ? target.slice(1) : target).split("/");
      const leaf = pieces.pop()!;
      for (const piece of pieces) {
        if (piece === "..") {
          if (!at.pop()) invalid();
        } else if (piece !== ".") at.push(segment(piece));
      }
      at.push(segment(leaf));
      const name = asciiLower(at.join("/"));
      if (relationship.test(name)) invalid();
      return entries.get(name);
    },
  };
}

import { preProcessFile } from "typescript";
import { createHash } from "node:crypto";
import { mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { basename, join } from "node:path";

/** SHA-512 in the same integrity format as npm pack and the registry. */
export function archiveIntegrity(path: string) {
  return integrity(readFileSync(path));
}
function integrity(bytes: Uint8Array) {
  return "sha512-" + createHash("sha512").update(bytes).digest("base64");
}

/** Save only the exact archives exercised by every consumer. Refuse an
 * existing destination so two attempts can never silently mix versions. */
export function retainArchives(
  directory: string,
  archives: readonly { path: string; integrity: string }[],
) {
  const verified = archives.map(({ path, integrity: expected }) => {
    const bytes = readFileSync(path);
    if (integrity(bytes) !== expected)
      throw Error("Archive integrity changed for " + basename(path));
    return { name: basename(path), bytes };
  });
  mkdirSync(directory);
  for (const { name, bytes } of verified)
    writeFileSync(join(directory, name), bytes, { flag: "wx" });
}

/** Enforce the package file list, including only chunks imported by its
 * public ESM or declaration entry points. A stale build must fail closed. */
export function checkArchiveFiles(
  required: readonly string[],
  paths: readonly string[],
  read: (file: string) => string,
) {
  const reachable = new Set(required);
  // Set traversal also visits newly discovered transitive imports once.
  for (const path of reachable) {
    if (!paths.includes(path)) throw Error("missing package file " + path);
    if (!path.startsWith("dist/")) continue;
    const { importedFiles } = preProcessFile(read(path));
    for (const { fileName } of importedFiles) {
      if (!fileName.startsWith(".")) continue;
      if (!/^\.\/[a-zA-Z0-9_-]+\.mjs$/.test(fileName))
        throw Error("unexpected local import " + fileName);
      // A type declaration names its runtime extension even when the
      // bundler has split the corresponding types into a different chunk.
      const chunk = "dist/" + fileName.slice(2);
      reachable.add(
        path.endsWith(".d.mts") ? chunk.replace(/\.mjs$/, ".d.mts") : chunk,
      );
    }
  }
  for (const path of paths)
    if (!reachable.has(path)) throw Error("unexpected package file " + path);
}

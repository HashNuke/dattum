import { execFileSync } from "node:child_process";
import { existsSync, realpathSync } from "node:fs";
import { join, posix } from "node:path";
import { checkFiles, fixture, reference, type Suite } from "./grid.js";
import type { InputSuite } from "./load.js";
import { origins } from "./origins.js";

/** Reconstruct paths by the pinned conversion layout. The sparse-checkout
 * pattern emitted by the CLI must be a literal filename, including its suffix. */
export function paths(name: Suite, files: string[]) {
  const origin = origins[name];
  if ("generated" in origin)
    throw Error("Generated suite has no original workbooks");
  const result = files.map((file) => {
    fixture(file);
    if (
      !/^[\w. /-]+$/.test(file) ||
      (file.endsWith(".xls") && origin.xls === 0)
    )
      throw Error("Unexpected original layout");
    const leaf = posix.basename(file);
    let path = file;
    if (name === "libreoffice") {
      const category = posix.dirname(file);
      if (category === "." || category.includes("/"))
        throw Error("Unknown LibreOffice category");
      path = posix.join(
        category,
        category === "fods" ? "" : "fods",
        leaf.replace(/\.xlsx$/, ".fods"),
      );
    }
    if (name === "poi") path = leaf;
    if (name === "gnumeric")
      path = (file.endsWith(".xls") ? "excel/" : "excel12/") + leaf;
    return origin.scope + "/" + path;
  });
  if (new Set(result).size !== result.length)
    throw Error("Original path collision");
  return result;
}

type Pin = {
  revision: string;
  scope: string;
  checksum: string;
  outside: number;
};
/** Compare the full scoped Git tree even in sparse clones. Only the exact
 * selected paths participate in the checksum. The decoder verifies their
 * individual digests again on the bytes it actually consumes. */
export function verifyTree(root: string, files: string[], pin: Pin) {
  const git = (...args: string[]) =>
    execFileSync("git", args, {
      cwd: root,
      env: { ...process.env, GIT_NO_LAZY_FETCH: "1" },
      encoding: "utf8",
    });
  if (git("rev-parse", "HEAD").trim() !== pin.revision)
    throw Error("Unexpected original revision");
  const tree = new Set(
    git("ls-tree", "--name-only", "-rz", "HEAD", "--", pin.scope)
      .split("\0")
      .filter(Boolean),
  );
  for (const file of files) {
    if (!tree.delete(file))
      throw Error("Original does not match the pinned tree");
    if (!existsSync(join(root, file))) throw Error("Missing original workbook");
  }
  if (tree.size !== pin.outside)
    throw Error("Unexpected additional tracked files");
  if (git("ls-files", "--others", "-z", "--", pin.scope))
    throw Error("Untracked files in original scope");
  if (
    git(
      "diff",
      "--cached",
      "--no-renames",
      "--name-only",
      "-z",
      "HEAD",
      "--",
      pin.scope,
    )
  )
    throw Error("Staged changes in original scope");
  const verified = new Map<string, string>();
  if (checkFiles(root, files, verified) !== pin.checksum)
    throw Error("Unexpected original bytes");
  return new Map(
    [...verified].map(([file, digest]) => [
      file,
      { path: join(root, file), digest },
    ]),
  );
}

/** Preserve the manifest pairing locally. A generated suite is explicitly
 * distinct from a missing checkout or an empty source directory. */
export function originals(directory: string, suite: InputSuite) {
  const name = suite.name;
  const origin = origins[name];
  if ("generated" in origin) return;
  if (!directory) throw Error("Supply a local DATTUM_SOURCES_DIR");
  const files = paths(
    name,
    suite.workbooks.map((b) => b.file),
  );
  const sources = verifyTree(realpathSync(join(directory, name)), files, {
    ...origin,
    revision: reference.suites[name].upstream,
  });
  return suite.workbooks.map((book, i) => {
    const file = files[i];
    const kind = file.endsWith(".xlsx")
      ? ("xlsx" as const)
      : file.endsWith(".xls")
        ? ("xls" as const)
        : ("fods" as const);
    return { book, kind, source: sources.get(file)! };
  });
}

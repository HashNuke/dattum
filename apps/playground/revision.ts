import { execFileSync } from "node:child_process";
import { createHash } from "node:crypto";
import { readFileSync } from "node:fs";

/** Capture build inputs without requiring Git when running from a source archive. */
export function revision() {
  const root = new URL("../../", import.meta.url);
  const lockHash = createHash("sha256")
    .update(readFileSync(new URL("package-lock.json", root)))
    .digest("hex");
  const git = (...args: string[]) =>
    execFileSync("git", args, {
      cwd: root,
      encoding: "utf8",
      stdio: ["ignore", "pipe", "ignore"],
    }).trim();
  try {
    return {
      revision: git("rev-parse", "HEAD"),
      dirty: !!git("status", "--porcelain"),
      lockHash,
    };
  } catch {
    return { revision: null, dirty: null, lockHash };
  }
}

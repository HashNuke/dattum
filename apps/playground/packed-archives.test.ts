import {
  mkdtempSync,
  readFileSync,
  rmSync,
  writeFileSync,
  existsSync,
} from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { expect, it } from "vitest";
import {
  archiveIntegrity,
  checkArchiveFiles,
  retainArchives,
} from "./packed-archives.js";

it("keeps the verified archive bytes in a fresh directory without overwriting an earlier release", () => {
  const root = mkdtempSync(join(tmpdir(), "dattum-archives-"));
  try {
    const archive = join(root, "dattum-formulas-0.0.1.tgz");
    writeFileSync(archive, "example tarball");
    const verified = { path: archive, integrity: archiveIntegrity(archive) };
    expect(verified.integrity).toMatch(/^sha512-/);
    const out = join(root, "verified");
    retainArchives(out, [verified]);
    expect(readFileSync(join(out, "dattum-formulas-0.0.1.tgz"), "utf8")).toBe(
      "example tarball",
    );
    expect(() => retainArchives(out, [verified])).toThrow();
    writeFileSync(archive, "changed after verification");
    const other = join(root, "unexpected");
    expect(() => retainArchives(other, [verified])).toThrow(/integrity/);
    expect(existsSync(other)).toBe(false);
  } finally {
    rmSync(root, { recursive: true, force: true });
  }
});

it("ships the transitive entry-point chunks, excluding unrelated scripts and declarations", () => {
  const source: Record<string, string> = {
    "dist/index.mjs": 'import "./chunk-1.mjs"; // import "./scratch.mjs";',
    "dist/chunk-1.mjs": 'export {sample} from "./data.mjs";',
    "dist/data.mjs": "export const sample=1;",
    "dist/index.d.mts": 'import {Sample} from "./api.mjs";',
    "dist/api.d.mts": "export type Sample=number;",
  };
  const expected = ["README.md", "dist/index.mjs", "dist/index.d.mts"];
  const files = ["README.md", ...Object.keys(source)];
  const read = (name: string) => source[name];
  expect(() => checkArchiveFiles(expected, files, read)).not.toThrow();
  for (const name of [
    "dist/scratch.mjs",
    "dist/internal.d.mts",
    "dist/index.mjs.map",
    ".npmrc",
  ]) {
    expect(() => checkArchiveFiles(expected, [...files, name], read)).toThrow(
      /unexpected/,
    );
  }
  expect(() =>
    checkArchiveFiles(
      expected,
      files.filter((p) => p !== "dist/data.mjs"),
      read,
    ),
  ).toThrow(/missing/);
});

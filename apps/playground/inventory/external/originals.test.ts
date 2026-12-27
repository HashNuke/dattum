import { execFileSync } from "node:child_process";
import { mkdtempSync, mkdirSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { expect, it } from "vitest";
import { checkFiles, inventory } from "./grid.js";
import { originals, paths, verifyTree } from "./originals.js";

it("maps original source layouts without guessing by stem", () => {
  expect(paths("libreoffice", ["fods/test.xlsx", "other/test.xlsx"])).toEqual([
    "sc/qa/unit/data/functions/fods/test.fods",
    "sc/qa/unit/data/functions/other/fods/test.fods",
  ]);
  expect(paths("gnumeric", ["functions/a.xls", "overview/b.xlsx"])).toEqual([
    "samples/excel/a.xls",
    "samples/excel12/b.xlsx",
  ]);
  expect(paths("poi", ["matrix/test.xls"])).toEqual([
    "test-data/spreadsheet/test.xls",
  ]);
  expect(paths("ironcalc", ["Math/a.xlsx"])).toEqual([
    "xlsx/tests/calc_tests/Math/a.xlsx",
  ]);
  expect(() => paths("poi", ["first/a.xls", "second/a.xls"])).toThrow(
    /collision/i,
  );
  for (const bad of ["../a.xls", "all/*.xlsx", "bad\\a.xlsx", "test.xls"])
    expect(() => paths("libreoffice", [bad])).toThrow();
  expect(() => paths("ironcalc-unit", ["a.xlsx"])).toThrow(/generated/i);
});

it("checks a pinned tree and exact bytes while counting other tracked files separately", () => {
  const root = mkdtempSync(join(tmpdir(), "dattam-checkout-"));
  const file = "books/source.xlsx";
  function git(...args: string[]) {
    return execFileSync(
      "git",
      [
        "-c",
        "user.name=Tests",
        "-c",
        "user.email=test@example.test",
        "-c",
        "commit.gpgSign=false",
        "-c",
        "core.hooksPath=/dev/null",
        ...args,
      ],
      { cwd: root, encoding: "utf8" },
    ).trim();
  }
  try {
    mkdirSync(join(root, "books"));
    git("init", "-q");
    writeFileSync(join(root, file), "sample");
    writeFileSync(join(root, "books/other.ods"), "outside the sample");
    git("add", "books");
    git("commit", "-qm", "Record a synthetic dataset");
    const pin = {
      revision: git("rev-parse", "HEAD"),
      scope: "books",
      outside: 1,
      checksum: checkFiles(root, [file]),
    };
    const known = verifyTree(root, [file], pin);
    expect(known.get(file)?.digest).toMatch(/^[a-f0-9]{64}$/);
    expect(() =>
      verifyTree(root, [file], { ...pin, revision: "0".repeat(40) }),
    ).toThrow(/revision/i);
    expect(() => verifyTree(root, ["books/absent.xlsx"], pin)).toThrow(/tree/i);
    expect(() => verifyTree(root, [file], { ...pin, outside: 0 })).toThrow(
      /additional/i,
    );
    const extra = join(root, "books/extra.xlsx");
    writeFileSync(extra, "extra");
    expect(() => verifyTree(root, [file], pin)).toThrow(/untracked/i);
    git("add", "books/extra.xlsx");
    expect(() => verifyTree(root, [file], pin)).toThrow(/staged/i);
    git("restore", "--staged", "--", "books/extra.xlsx");
    rmSync(extra);
    writeFileSync(join(root, file), "changed");
    expect(() => verifyTree(root, [file], pin)).toThrow(/bytes/i);
    rmSync(join(root, file));
    expect(() => verifyTree(root, [file], pin)).toThrow(/missing/i);
  } finally {
    rmSync(root, { recursive: true, force: true });
  }
});

it.skipIf(!process.env.DATTAM_GRID_DIR || !process.env.DATTAM_SOURCES_DIR)(
  "accounts for all original files and keeps generated inputs distinct",
  async () => {
    const counts: Record<string, number> = {};
    for (const suite of await inventory(process.env.DATTAM_GRID_DIR!)) {
      const books = originals(process.env.DATTAM_SOURCES_DIR!, suite);
      if (!books) {
        counts.generated = (counts.generated ?? 0) + suite.workbooks.length;
        continue;
      }
      expect(books.map((b) => b.book.file)).toEqual(
        suite.workbooks.map((b) => b.file),
      );
      for (const item of books)
        counts[item.kind] = (counts[item.kind] ?? 0) + 1;
    }
    expect(counts).toEqual({ generated: 1015, xlsx: 230, xls: 37, fods: 514 });
  },
  25000,
);

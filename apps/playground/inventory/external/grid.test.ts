import { tmpdir } from "node:os";
import { mkdtempSync, writeFileSync, rmSync, symlinkSync } from "node:fs";
import { join } from "node:path";
import { expect, it } from "vitest";
import {
  groupCases,
  fixture,
  checkFiles,
  inventory,
  reference,
  type ReferenceRow,
} from "./grid.js";

const source: ReferenceRow = {
  suite: "poi",
  id: "source/a.xls#Tests#key",
  file: "source/a.xls",
  sheet: "Tests",
  ref: "B1",
  formula: "A1+A1",
  functions: [],
  excelValue: 24,
  excelDroppedFormula: false,
  oracleApp: "Microsoft Excel 16.0 (20527)",
};
const files = ["source/a.xls", "empty.xlsx"];
const groups = (rows: ReferenceRow[], names = files) =>
  groupCases("poi", names, rows, () => undefined);
it("keeps all source files, including unscored workbooks, and omits the competing reader's answer", () => {
  const row = {
    ...source,
    apiaryValue: "other",
    match: true,
    upstreamLiteral: "private",
  };
  const result = groups([row]);
  expect(result.map((r) => [r.file, r.name, r.cases.length])).toEqual([
    ["source/a.xls", "source/a.xlsx", 1],
    ["empty.xlsx", "empty.xlsx", 0],
  ]);
  expect(result[0].cases[0]).toMatchObject({
    sheet: "Tests",
    ref: "B1",
    excelValue: 24,
  });
  expect(JSON.stringify(result)).not.toMatch(/apiary|other|private|match/);
});

it("uses the external exclusion policy and retains the reason without grading any engine", () => {
  const [book] = groupCases("poi", files, [source], () => "volatile");
  expect(book.cases[0].skip).toBe("volatile");
  expect(book.cases[0]).not.toHaveProperty("pass");
});

it("rejects duplicated, missing, ambiguous or different identities", () => {
  for (const rows of [
    [source, source],
    [source, { ...source, id: "different" }],
    [source, { ...source, ref: "C2" }],
  ])
    expect(() => groups(rows)).toThrow();
  for (const change of [
    { file: "extra.xlsx" },
    { ref: "A0" },
    { suite: "ironcalc" },
    { oracleApp: "different" },
    { formula: undefined },
    { functions: [1] },
    { loadError: "unreadable" },
  ])
    expect(() => groups([{ ...source, ...change } as ReferenceRow])).toThrow();
  expect(() => groups([], ["a.xls", "a.xlsx"])).toThrow();
  expect(() => groups([], ["a.xls", "a.xls"])).toThrow();
  for (const bad of [
    "../../a.xlsx",
    "C:\\x.xls",
    "/x.xls",
    "./a.xlsx",
    "a//x.xls",
    "a.xlsm",
    "x.xls\n",
  ])
    expect(() => fixture(bad)).toThrow();
});

it("pins paths as well as file bytes and refuses symbolic links", () => {
  const folder = mkdtempSync(join(tmpdir(), "grid-proof-"));
  try {
    writeFileSync(join(folder, "a"), "local");
    writeFileSync(join(folder, "b"), "local");
    const pin = checkFiles(folder, ["a", "b"]);
    expect(checkFiles(folder, ["b", "a"])).toBe(pin);
    expect(checkFiles(folder, ["a"])).not.toBe(pin);
    expect(checkFiles(folder, ["a"])).not.toBe(checkFiles(folder, ["b"]));
    writeFileSync(join(folder, "a"), "new");
    expect(checkFiles(folder, ["a", "b"])).not.toBe(pin);
    symlinkSync(join(folder, "a"), join(folder, "alias"));
    expect(() => checkFiles(folder, ["alias"])).toThrow();
  } finally {
    rmSync(folder, { recursive: true, force: true });
  }
});

it("fails cleanly without a local benchmark and rejects unknown suites", async () => {
  await expect(inventory("")).rejects.toThrow(/local/i);
  await expect(inventory("folder", ["unlisted"])).rejects.toThrow(/suite/i);
});

const root = process.env.DATTUM_GRID_DIR;
it.skipIf(!root)(
  "reconciles all physical fixtures and exclusions with the published Excel baseline",
  async () => {
    const suites = await inventory(root!);
    expect(suites).toHaveLength(8);
    const books = suites.flatMap((s) => s.workbooks);
    const cases = books.flatMap((b) => b.cases);
    expect(books).toHaveLength(1796);
    expect(books.filter((b) => !b.cases.length)).toHaveLength(13);
    expect(cases).toHaveLength(103758);
    expect(cases.filter((r) => !r.skip)).toHaveLength(102516);
    for (const suite of suites) {
      const pin = reference.suites[suite.name];
      expect(suite.workbooks).toHaveLength(pin.files);
      expect(suite.summary).toMatchObject({
        rows: pin.rows,
        eligible: pin.eligible,
        withoutCases: pin.withoutCases,
      });
      expect(JSON.stringify(suite.summary)).not.toMatch(
        /apiary|\.xls|"formula":|excelValue/,
      );
    }
    expect(await inventory(root!, ["poi"]).then((r) => r[0].summary)).toEqual(
      suites.find((s) => s.name === "poi")!.summary,
    );
  },
  30000,
);

it.skipIf(!root)(
  "snapshots a host's suite choice before loading the reference policy",
  async () => {
    const names = ["poi"];
    const run = inventory(root!, names);
    names.splice(0, 1, "gnumeric", "gnumeric");
    expect((await run).map((s) => s.name)).toEqual(["poi"]);
  },
);

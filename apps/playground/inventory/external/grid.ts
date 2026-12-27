/** Developer-only adapter to the original, locally checked out GRID benchmark.
 * No workbook, expected value or expression crosses into the playground UI. */
import { execFileSync } from "node:child_process";
import { createHash } from "node:crypto";
import { lstatSync, readFileSync, readdirSync, realpathSync } from "node:fs";
import { join, resolve } from "node:path";
import { pathToFileURL } from "node:url";
import reference from "./reference.json" with { type: "json" };
export { reference };
export type Suite = keyof typeof reference.suites;
export type Scalar = string | number | boolean | null;
export type ReferenceRow = {
  suite: string;
  id: string;
  file: string;
  sheet: string;
  ref: string;
  formula: string;
  fileFormula?: string;
  functions: string[];
  oracleApp: string;
  excelValue: Scalar;
  excelDroppedFormula: boolean;
  volatilePrecedent?: string;
  loadError?: string;
  spill?: { excelRange: string; excelValues: Scalar[][] };
};
export type Scenario = Pick<
  ReferenceRow,
  "id" | "sheet" | "ref" | "excelValue" | "functions" | "spill"
> & {
  skip?: string;
};
type Example = { file: string; name: string; cases: Scenario[] };

const report = "reports/grid-19.0.0";
const digest = (bytes: Buffer) =>
  createHash("sha256").update(bytes).digest("hex");
const invariant = (ok: unknown, reason: string) => {
  if (!ok) throw Error(reason);
};

/** The manifest preserves the original suffix. Excel saved even BIFF inputs
 * as XLSX in this release. Neither reading those nor scoring them tests BIFF. */
export function fixture(file: string) {
  if (
    typeof file !== "string" ||
    (!file.endsWith(".xls") && !file.endsWith(".xlsx")) ||
    /[:\\\r\n]/.test(file) ||
    file.split("/").some((part) => !part || part === "." || part === "..")
  )
    throw Error("Unexpected fixture path");
  return file.replace(/\.xls$/, ".xlsx");
}

function safe(root: string, name: string) {
  const path = join(root, name);
  invariant(
    realpathSync(path) === path && lstatSync(path).isFile(),
    "Expected a regular reference file",
  );
  return path;
}

/** Commit to every relative path, including any extra file, in UTF-8 byte order.
 * Hash the exact bytes before interpreting any externally supplied data. */
export function checkFiles(
  root: string,
  paths: string[],
  verified?: Map<string, string>,
) {
  const checksum = createHash("sha256");
  for (const name of paths
    .slice()
    .sort((x, y) => Buffer.compare(Buffer.from(x), Buffer.from(y)))) {
    const bytes = readFileSync(safe(root, name));
    const hash = digest(bytes);
    verified?.set(name, hash);
    checksum.update(name + "\0" + hash + "\n");
  }
  return checksum.digest("hex");
}

/** Derive membership exclusively from the external manifests. A file with
 * zero scored cells still participates in all file-load measurements. */
export function groupCases(
  suite: Suite,
  names: string[],
  rows: ReferenceRow[],
  excluded: (row: ReferenceRow) => string | undefined,
) {
  const books = new Map<string, Example>();
  const targets = new Set<string>();
  for (const file of names) {
    const name = fixture(file);
    invariant(!targets.has(name), "Duplicate or ambiguous workbook");
    targets.add(name);
    books.set(file, { file, name, cases: [] });
  }
  const ids = new Set<string>(),
    cells = new Set<string>();
  for (const row of rows) {
    const book = books.get(row.file);
    if (
      !book ||
      row.suite !== suite ||
      row.oracleApp !== reference.oracle ||
      row.loadError !== undefined ||
      !row.id ||
      !row.sheet ||
      !/^[A-Z]{1,3}[1-9]\d*$/.test(row.ref) ||
      typeof row.formula !== "string" ||
      typeof row.excelDroppedFormula !== "boolean" ||
      !Array.isArray(row.functions) ||
      !row.functions.every((s) => typeof s === "string")
    )
      throw Error("Reference case disagrees with suite");
    const cell = JSON.stringify([row.file, row.sheet, row.ref]);
    invariant(
      !ids.has(row.id) && !cells.has(cell),
      "Duplicate case key or address",
    );
    ids.add(row.id);
    cells.add(cell);
    const { id, sheet, ref, functions, excelValue, spill } = row;
    // The competing engine's answers, match flag and interpretation of the
    // formula have no place in our calculation path.
    book.cases.push({
      id,
      sheet,
      ref,
      functions,
      excelValue,
      skip: excluded(row),
      spill: spill && {
        excelRange: spill.excelRange,
        excelValues: spill.excelValues,
      },
    });
  }
  return [...books.values()];
}

const json = (root: string, path: string) =>
  JSON.parse(readFileSync(safe(root, path), "utf8"));
function files(root: string, base: string): string[] {
  return readdirSync(join(root, base), { withFileTypes: true }).flatMap(
    (item) => {
      const name = base + "/" + item.name;
      return item.isDirectory() ? files(root, name) : [name];
    },
  );
}

/** Only use the published classifier's exclusion reasons. Verify the source
 * files, manifest, catalogue and model dependencies before importing it. */
async function exclusionPolicy(root: string) {
  const inputs = [
    "package.json",
    "tsconfig.json",
    "data/functions.json",
    "THIRD-PARTY-NOTICES",
    "LICENSE",
    "METHOD.md",
    "reports/LICENSE",
    report + "/manifest.json",
    ...files(root, "src/model"),
  ];
  invariant(
    checkFiles(root, inputs) === reference.checksum,
    "GRID model checksum mismatch",
  );
  const url = pathToFileURL(safe(root, "src/model/classify.ts")).href;
  const { classify } = await import(/* @vite-ignore */ url);
  const catalogue = json(root, "data/functions.json");
  return (row: ReferenceRow): string | undefined =>
    classify(row, catalogue).skipReason;
}

function readSuite(
  root: string,
  name: Suite,
  excluded: Awaited<ReturnType<typeof exclusionPolicy>>,
) {
  const pin = reference.suites[name];
  const base = "suites/" + name;
  const manifest = base + "/manifest.json";
  const records = report + "/" + name + ".jsonl.bz2";
  const paths = files(root, base + "/excel");
  const verified = new Map<string, string>();
  invariant(
    checkFiles(root, [manifest, records, ...paths], verified) === pin.checksum,
    "GRID " + name + " checksum mismatch",
  );
  const expected = json(root, report + "/manifest.json").suites[name];
  const source = json(root, manifest);
  invariant(
    source.commit === pin.upstream &&
      expected.commit === source.commit &&
      expected.excel.app === reference.oracle &&
      expected.files === pin.files &&
      source.files.length === pin.files &&
      paths.length === pin.files &&
      expected.cases === pin.rows,
    "Unexpected suite revision or size",
  );
  const names: string[] = source.files.map(
    (file: { file: string }) => file.file,
  );
  const all = new Set(paths);
  invariant(
    names.every((file) => all.has(base + "/excel/" + fixture(file))),
    "Missing fixture",
  );
  const cases = execFileSync("bzip2", ["-dc"], {
    input: readFileSync(safe(root, records)),
    maxBuffer: 128 * 1024 * 1024,
    encoding: "utf8",
  })
    .trimEnd()
    .split("\n")
    .map((line) => JSON.parse(line) as ReferenceRow);
  const workbooks = groupCases(name, names, cases, excluded).map((book) => {
    const file = base + "/excel/" + book.name;
    return {
      ...book,
      source: { path: safe(root, file), digest: verified.get(file)! },
    };
  });
  const skips: Record<string, number> = {};
  let eligible = 0,
    spills = 0;
  for (const book of workbooks) {
    for (const c of book.cases) {
      if (c.skip) skips[c.skip] = (skips[c.skip] ?? 0) + 1;
      else {
        eligible++;
        if (c.spill && c.spill.excelRange !== c.ref) spills++;
      }
    }
  }
  const withoutCases = workbooks.filter((b) => !b.cases.length).length;
  invariant(
    eligible === pin.eligible &&
      withoutCases === pin.withoutCases &&
      cases.length === pin.rows,
    "Published exclusions or row counts changed for " + name,
  );
  return {
    name,
    workbooks,
    summary: {
      name,
      files: pin.files,
      withoutCases,
      rows: pin.rows,
      eligible,
      spills,
      skips,
    },
  };
}

/** Inspect all eight suites or a unique selection without fetching any files. */
export async function inventory(
  directory: string,
  requested: readonly string[] = Object.keys(reference.suites),
) {
  const selection = [...requested];
  if (!directory) throw Error("Supply a local GRID checkout");
  if (
    !selection.length ||
    new Set(selection).size !== selection.length ||
    !selection.every((name) => Object.hasOwn(reference.suites, name))
  )
    throw Error("Choose a known suite once");
  const root = realpathSync(resolve(directory));
  invariant(
    execFileSync("git", ["rev-parse", "HEAD"], {
      cwd: root,
      encoding: "utf8",
    }).trim() === reference.revision,
    "Unexpected GRID revision",
  );
  const excluded = await exclusionPolicy(root);
  return (selection as Suite[]).map((name) => readSuite(root, name, excluded));
}

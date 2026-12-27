# Verify an embedding build

Use Node, npm and Chromium. Run from the repository root. Set `DATTUM_CHROMIUM` to an existing Chromium executable or install the browser for the workspace Playwright version.

```sh
npm ci
npm test
npm run lint
npm run format:check
npm run typecheck
npm run docs:api
npm run test:embedding
npm run test:packed
```

The packaged check builds all five public workspaces. It installs the formulas tarball alone and checks its README example, runtime and declarations without DOM types. It then installs all five into two isolated projects with React 18 and 19. Each consumer uses the package exports and one physical copy of core and formulas. The harness verifies that a duplicate copy would be detected. It checks declarations in NodeNext and Bundler modes with library checking enabled. External dependencies may require npm registry access. Dattum registry fallback and install scripts are disabled in these projects.

## Prepare a synchronized release

Use one version across the five public workspaces. The root and playground stay private. Check the [package changelogs](../../CHANGELOG.md) for user-facing changes and migration steps.

1. With the first user-facing change, add an entry to each affected package’s `CHANGELOG.md` under **Unreleased**. Group entries by Added, Changed, Fixed and Removed as needed. Run `npm run changeset` and commit the relevant changeset alongside the entry, code and tests.
2. Review `npx changeset status --since=origin/main` before versioning. The five packages form a fixed group. Run `npx changeset version` once for a planned bump, check all exact sibling dependencies and refresh the root lockfile with `npm install --package-lock-only --ignore-scripts`. Changesets updates versions. Keep the histories hand-written.
3. Date the new version in every history using `## X.Y.Z - YYYY-MM-DD`. Describe a dependency-only update or a version alignment when a package has no direct changes. Review the staged histories and version changes together. The initial 0.0.1 release consolidates the development changesets manually.
4. Commit through a release pull request, run all checks, then merge with a merge commit. Build again from a clean checkout of the resulting remote main revision. Verify the commit and a clean worktree before publishing. Check that `npx changeset status --since=HEAD` lists no further releases.

### Retain tested archives

Run the checks at the top of this page from the repository root. To save the exact archives that pass the installed tests, set `DATTUM_PACK_DIR` to a new directory outside the checkout. Its parent must already exist.

```sh
release_dir=$(mktemp -d)
DATTUM_PACK_DIR="$release_dir/packages" npm run test:packed
```

The check compares each archive with npm’s SHA-512 integrity value, checks distributable files and rejects an existing output directory. It saves the tested bytes only after both React consumers pass. Inspect the tarballs, version, authorship, notices, exported files and dependency graph. Check the public registry account and organization membership before any upload.

```sh
npm whoami --registry=https://registry.npmjs.org/
npm org ls dattum --registry=https://registry.npmjs.org/
for package in formulas core dom react xlsx
do
  npm publish "$release_dir/packages/dattum-$package-"*.tgz --ignore-scripts --access public --registry=https://registry.npmjs.org/ --dry-run
done
```

Only publish with explicit authorization. Use the same tested archives in dependency order, starting with formulas and core. After each upload, verify the public version, latest tag and `dist.integrity` against the local archive before continuing. On interruption, reconcile published versions and their integrity first. Stop on a mismatch. A published version cannot be replaced. Finally install all five versions in a new project outside the repository and repeat the editor and file smoke tests.

## Migrate a local checkout from Dattam

- Replace `@dattam/` with `@dattum/` in imports, stylesheet paths, dependencies and build aliases. Use `DattumProvider` in place of `DattamProvider`. Keep one installed copy each of core and formulas.
- Update host selectors, custom properties, data attributes and events such as `dattum-copy-error` to the `dattum` prefix. Treat generated transaction IDs as opaque identifiers.
- Change development environment variables from `DATTAM_*` to `DATTUM_*` and reinstall with `npm ci`. The scoring identifier in archived benchmark reports and the namespaces in historical synthetic inputs remain stable. Existing files do not need a product-name rewrite.
- Core continues to export formula parsing, reference copying, highlighting and the workbook calculation adapter. For standalone calculation, see the [formulas guide](../usage/formulas.md#calculate-without-the-editor).

## Verified feature matrix

| Area                                                                                   | Verified behavior                                                                                          | Boundary                                                                                      |
| -------------------------------------------------------------------------------------- | ---------------------------------------------------------------------------------------------------------- | --------------------------------------------------------------------------------------------- |
| [Embedding](../usage/embedding.md)                                                     | Node ESM, plain browser DOM, composed and prebuilt React, CSS export, editor replacement and cleanup       | Installed ESM tarballs. CommonJS is outside this check                                        |
| Keyboard and accessibility                                                             | F2, Enter, focus return with Escape, toolbar arrows, Ctrl+B, named controls, validation failure and retry  | Chromium smoke checks only. Screen readers and complete WCAG conformance remain unverified    |
| [Records](../usage/strict-records.md) and [filters](../usage/filters.md)               | Typed fields, ID-based writes, visible selection and copy                                                  | Filtering is opt-in. The basic grid mounts every cell                                         |
| [Calculation](../usage/formulas.md) and [formatting](../usage/number-formats.md)       | Supported expression grammar, dependency queries and selected number and visual formats                    | Partial Excel semantics. Literal cell entry does not automatically execute formulas           |
| [XLSX](../usage/workbooks.md) and [tables](../usage/tables.md)                         | Local worker, selected scalar and formatting cases, one editable local sum PivotTable, named Calc fixtures | No full OOXML claim. Desktop Excel, ODS and macro workflows remain unverified or unsupported  |
| [Collaboration](../usage/collaboration.md) and [agent access](../usage/agent-tools.md) | Checked proposals, guest reload, delayed delivery and shared calculated results                            | Host supplies identity, permission, durability and transport. One pending literal per replica |

## Reproduce the workbook exercises

The production contents check runs the two [worksheet exercises](../usage/spreadsheet.md#follow-an-exercise-beside-the-grid)
on desktop and touch. To keep the four synthetic downloads, set
`DATTUM_OUTPUT` to an existing local directory before running
`node --import tsx apps/playground/check-contents.ts`. The output also
includes files from the other walkthroughs. Use an empty directory.

Compare `exercise-sales-50.xlsx` with `exercise-sales-200.xlsx` and
the corresponding `exercise-blank` pair. The check compares every
uncompressed part and reopens the second copy in the playground. For
independent verification, inspect each file before another application
resaves it. In Calc check sheet names, source order, the merged label,
currency, SUM source and first total. Edit the input and force a full
recalculation. Expected totals are in the exercise guide.

## Packed browser evidence

The plain sample now uses `createWorkbookEditor(workbook)`. The packed test
also builds a copy called `plain-overload` that uses `createSpreadsheet({
workbook })`. Both versions run the same browser scenario with the same
32,000-byte JS and 3,200-byte CSS gzip ceilings. Compare the JS sizes in
the two reports to measure the cost of retaining the text-grid constructor.

The same Playwright scenario runs on the gallery and isolated production consumers. It goes offline after initial mount, edits a cell, rejects an invalid draft, retries, toggles Bold, navigates the toolbar, previews and commits paste, remounts and replaces the editor. The full consumer also writes and reopens XLSX offline. The test checks the initial request list and fails on unexpected network access or leaked mounts.

A separate `embed.workbook` scenario imports the optional calculation and
number tools in all three installed host examples. It edits an amount,
checks the independently specified total before and after the edit, tests
history, applies Currency and Bold, checks formula protection and resizes
a heading. A remount keeps the document and resets the view override.
Unmount twice while an asynchronous command is pending. Resolving the
command and changing the editor after unmount must leave the host empty
with no further menu updates. This scenario reports its own compressed
size. Use `embed.load` for the minimal bundle limits.

Reference measurements use Node 26.8.1, TypeScript 6.0.3, Chromium 159.0.8154.6 and minified esbuild output. Sizes below are gzip bytes for the complete consumer JS, including React and React DOM where used. Shared CSS is 2,882 gzip bytes. These are local bundle measurements. The harness serves synthetic responses and logs one navigation-to-first-editor timing per fresh page. Network transfer rates, memory and timing percentiles are unavailable.

| Consumer                   | React 18.3.1 installation | React 19.3.1 installation |
| -------------------------- | ------------------------: | ------------------------: |
| Plain JS, no React runtime |                    28,786 |                    28,786 |
| Composed React             |                    74,641 |                    98,038 |
| Prebuilt React             |                    74,648 |                    98,053 |
| Prebuilt plus XLSX         |                   118,020 |                   141,337 |

Compare like-for-like builds. The harness enforces gzip ceilings of 32,000 bytes for plain JS, 83,000 and 109,000 for the respective React builds, 52,000 more for XLSX and 3,200 for CSS. Each page requests HTML, JS and CSS. The playground includes all demos and currently emits a Vite warning for an initial chunk above 500 kB. Its bundle is separate from the packed host measurements.

### Check optional XLSX worker sizes

Run `npm test -- packages/xlsx/worker-boundary.test.ts` when changing the workbook or a codec dependency. It resolves core to source and checks how many bytes from the editor transactions module reach each worker. An input may appear in the build graph even when the bundler removes its entire body. Only emitted bytes count. The installed package check also looks for an editor-only diagnostic in each worker bundle and verifies its presence in a separate editor build.

Run `npm run test:packed` with Chromium available. In `xlsx.inspection`, check the gzip sizes for the import-only and combined import/export consumers (each up to 52,000 bytes above the existing core) and for the separate inspector (up to 23,000 bytes). In `xlsx.preservation`, check the optional preservation entry on its own (up to 54,000 bytes). The inspector measurement includes its small test harness. The preservation measurement excludes the browser exercise and the surrounding editor.

The offline exercise uses the installed packages to open the [Strict metadata fixture](../../packages/xlsx/fixtures/metadata-strict.xlsx) from the repository. It handles an oversized buffer before worker startup and cancels a dispatched job. It checks that an edited copy reopens with B1 at 8 and the original stays at 5. All six workers must terminate. An unchanged request and a mixed text and number edit must both return without file bytes.

## Check XLSX with the Open XML SDK

Run this optional check on the original synthetic downloads before
opening and saving them with another application. Use a separate console
project and [DocumentFormat.OpenXml 3.5.1](https://www.nuget.org/packages/DocumentFormat.OpenXml/3.5.1).
The recorded run used .NET SDK 10.0.405 on Linux.

```sh
dotnet new console -o Check
cd Check
dotnet add package DocumentFormat.OpenXml --version 3.5.1
```

Replace `Program.cs` with the following code.

```cs
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;

var validator = new OpenXmlValidator(FileFormatVersions.Microsoft365);
foreach (var file in args) {
    using var book = SpreadsheetDocument.Open(file, false);
    var errors = validator.Validate(book).ToList();
    Console.WriteLine($"{file} has {errors.Count} errors");
    foreach (var error in errors)
        Console.WriteLine($"{error.Id} {error.Path?.XPath} {error.Description}");
    if (errors.Count != 0) Environment.ExitCode = 1;
}
```

Run `dotnet run -- /path/to/downloads/exercise-*.xlsx`. Expect zero
errors on the four current exercise files. As a negative control run it
on the historical `packages/xlsx/fixtures/styles.xlsx`. Expect an error
for the third font in the style sheet. The old writer put color before
size. The SDK rejected that order even though Calc and the ECMA XML
schemas accepted the file.

Keep validator, schema and application checks separate. This SDK target
does not run Excel. Check the original XML against the matching schema
before any library converts namespaces or changes the package.

## Compare alternate cell values

Test the two [Orders alternatives](../../packages/xlsx/fixtures/README.md#alternative-values-in-orders) and their plain controls. Use the same SDK console project described above. [Microsoft's processing settings](https://learn.microsoft.com/en-us/office/open-xml/general/introduction-to-markup-compatibility) let a reader target a specific Office version. Compare individual settings explicitly. The [3.5.1 selection code](https://github.com/dotnet/Open-XML-SDK/blob/v3.5.1/src/DocumentFormat.OpenXml.Framework/MCContext.cs#L384-L442) checks each required namespace for that target.

```cs
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;

foreach (var file in args)
{
    using var raw = SpreadsheetDocument.Open(file, false);
    var validator = new OpenXmlValidator(FileFormatVersions.Microsoft365);
    Console.WriteLine($"{Path.GetFileName(file)} errors {validator.Validate(raw).Count()}");
    foreach (var target in new[] { FileFormatVersions.Office2007, FileFormatVersions.Microsoft365 })
    {
        var settings = new OpenSettings {
            MarkupCompatibilityProcessSettings = new MarkupCompatibilityProcessSettings(
                MarkupCompatibilityProcessMode.ProcessAllParts, target)
        };
        using var doc = SpreadsheetDocument.Open(file, false, settings);
        var cells = doc.WorkbookPart!.WorksheetParts.Single().Worksheet.Descendants<Cell>();
        var values = cells.Where(c => c.CellReference?.Value is "B1" or "C1");
        foreach (var c in values)
            Console.WriteLine($"{target} {c.CellReference} {c.CellFormula?.Text} {c.CellValue?.Text}");
    }
}
```

Run `dotnet run --` followed by the four local paths. Open the originals separately in Calc, recalculate and read B1, C1 and the C1 formula. Keep the originals untouched.

| Reader and setting                      | Plain B1 | Alternate B1 | Alternate C1    |
| --------------------------------------- | -------: | -----------: | --------------- |
| Dattum, matching spreadsheet vocabulary |        5 |            5 | Stored 10       |
| Open XML SDK 3.5.1, Office 2007         |        5 |            5 | Stored 10       |
| Open XML SDK 3.5.1, Microsoft 365       |        5 |           37 | Stored 10       |
| LibreOffice Calc 26.2.7.3               |        5 |           37 | Recalculated 74 |

Both dialects gave the same results. The SDK reported zero validation errors in all four files. The formula is `=B1*2` in each selected version. Only Calc recalculated it in this comparison. The SDK target names describe processor settings. Desktop Excel requires a separate run. Keep the disagreement visible when testing edited downloads.

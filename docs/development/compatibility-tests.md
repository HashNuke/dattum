# Check the external Excel reference set

Use the [GRID Spreadsheet Benchmark v1](https://github.com/GRID-is/spreadsheet-benchmark/tree/7b6278e39e38453a0420d5c0b3786ca860f3064d) for a fixed set of workbooks recalculated by Excel for Windows 16.0 build 20527. Inventory counts available inputs. Replay measures file acceptance and calculation on those inputs.

## Run locally

Install the repository dependencies with `npm ci`. Use Git, Node.js and the `bzip2` command. Keep the upstream checkout outside the Dattum worktree. For browser checks, [set up Chromium](benchmarks.md#comparing-presentation-paths) with `npx playwright install chromium` or set `DATTUM_CHROMIUM` to an existing executable. Once the source files, dependencies and browser are available the checks run offline.

```sh
export DATTUM_GRID_DIR="$HOME/standards/grid-benchmark"
git clone https://github.com/GRID-is/spreadsheet-benchmark.git "$DATTUM_GRID_DIR"
git -C "$DATTUM_GRID_DIR" checkout --detach 7b6278e39e38453a0420d5c0b3786ca860f3064d
npm run --silent bench:compatibility -- inventory > ../formula-inventory.json
npm run --silent bench:compatibility -- inventory poi libreoffice > ../two-suites.json
npm run test:compatibility
```

The inventory reads the local checkout indicated by `DATTUM_GRID_DIR`. It verifies the revision, the benchmark's model code, its dependencies, the catalogue, the manifests, the compressed reference records and every Excel file in each selected suite. The digest covers relative UTF-8 paths in byte order and file hashes. It then imports the pinned upstream classifier locally to obtain the exclusion reason. No upstream dependency installation is needed. The classifier's pass and fail results and competitors' answers stay out of Dattum's reports. Data is read only after the checksum for its group matches. Return to an unchanged checkout if it fails.

The optional integration tests use the complete inventory and a short replay when the variable is set. Prepare the dependency below before running them. Without a local reference, the tests requiring external files are skipped. To exercise a freshly generated full summary through the browser as well, supply its path in `DATTUM_GRID_REPORT` when running the final command.

## Run Excel comparisons

For the optional developer replay install [uv](https://docs.astral.sh/uv/) and Python 3.11 or later. Cache the pinned openpyxl dependency once, then use offline mode. The spreadsheet editor and playground continue to work with npm alone.

```sh
dir=apps/playground/inventory/external
uv run --script "$dir/projection.py" . < /dev/null
npm test -- apps/playground/inventory/external
PYTHONDONTWRITEBYTECODE=1 uv run --offline --with openpyxl==3.1.5 python -m unittest discover -s "$dir"
npm run --silent bench:compatibility -- replay fast-formula-parser > ../small-run.json
npm run --silent bench:compatibility -- replay --save-cases ../before-cases.json > ../before.json
```

The first example exercises ten workbooks. Use one or more suite names from the table below to target a change. Omit the names for the full check before release. The CLI runs each suite sequentially. Every workbook has a 60-second evaluation deadline including the control reads. A terminated worker counts as a failure and the next file starts in a fresh process. Original reader limits apply. Preparing a suite's independent inputs has its own 60-second deadline.

After making a change, compare the same suite selection with the saved observations.

```sh
npm run --silent bench:compatibility -- replay --compare ../before-cases.json --save-cases ../after-cases.json > ../after.json
```

- Exit 0 indicates a valid run with no detected losses against the supplied comparison. Omitting `--compare` measures a baseline without a regression check.
- Exit 1 indicates an invalid run. Check the source pin, offline dependency cache, file paths and case selection.
- Exit 2 indicates a lost match or a workbook that no longer opens. An exact match becoming a tolerance match counts as a loss. Improved results elsewhere cannot cancel losses. Read the counts and example identifiers from stderr. Stdout still contains the current summary.

Case files store opaque identifiers, source pins, build identifiers and individual outcome categories. Save them to unused paths outside the checkout. Keep them private. Changing the input, coordinates, eligibility, scoring method or reference release calls for a fresh baseline. Use clean Git commits for publishable comparisons. A source tree with local changes is labeled in the summary.

### How to interpret a measurement

1. **Dattum XLSX reader** uses the product decoder on the original Excel file. It checks every sheet and the stored typed data against independent XML extraction. The score includes all eligible rows in refused files as failures. File counts include workbooks that have no scored cases. A successful load can still have warnings and editing restrictions.
2. **Independent reader** uses the same calculation engine with input from a separate Python XML reader. The reader keeps serial dates numeric, distinguishes errors from strings, reads the known rich error metadata and translates shared formulas using openpyxl. This route helps isolate formula gaps from import gaps.
3. **Both routes** calculate a fresh workbook without saved formula answers. Each runs again with changed cache types and changed spill output values. A difference in calculated answers invalidates the run. Unsupported formula owners and unverified arrays propagate a distinct dependency error. The current diagnostic gives no credit for array annotations or spill results. These need independent shape and all-cell verification. This adapter is specific to the pinned release. For example, it guards literal INDIRECT ranges, while indirectly constructed range text still needs additional coverage.
4. **Exact** requires the expected type and value at the expected address. A separate count includes exact matches plus numeric differences strictly below `5e-8` or `5e-8 * hypot(x, y)`, and accepts blank and empty text as equivalent. A matching fallback error from an unsupported expression earns no credit. The calculation clock uses 9 November 2026 at 00:00 UTC and the en-US locale. The real start time, elapsed time, machine configuration, revision and lockfile digest remain in each report.
5. **Result details** includes the alternative denominator that counts otherwise excluded cases in unreadable files. The headline weights cases equally. The suite mean gives each included suite the same weight. GRID's function tags can overlap, so a case mentioning two functions belongs to both filters. These are upstream tags, with parameter names and ambiguous cell-like tags grouped separately. They do not prove a function is implemented.

These measurements cover formula cases in Excel-saved files. Keep them separate from desktop Excel round trips, schema conformance, writing quality and GRID's published leaderboard.

## Read the report

Run `npm run dev` and open the local playground at `/demos/benchmarks/#excel`, or choose **Excel compatibility** in the benchmark playground. Use **Open summary** for the JSON output above. The page checks the version, source, reference engine, build metadata, suite identities and totals. Earlier revisions or locally changed builds are labeled separately. The **Test suite** control filters the table and command. **Show reference** returns to the complete inventory.

Select **Calculation input** and **Function tag** to examine a replay. Expand **Result details**, **Workbook loading** and **Run details** for counts and methodology. Opening a local report does not upload it. An invalid report leaves the last valid view intact.

A host can explicitly publish a clean, aggregate replay with a static build. `DATTUM_GRID_SAMPLE="$PWD/../before.json" npm run build` includes the validated summary as a same-origin JSON asset. **View recorded run** fetches it on request. Omit the variable to keep a build free of recorded results. The browser check accepts `DATTUM_GRID_REPLAY` for opening a local full replay through the file picker. Set both variables to full reports to exercise both paths in `npm run test:compatibility`.

The reference contains 1,796 physical files and 103,758 case records. Thirteen files lack a formula case and still belong in the file-load count. For sources originally named with an XLS suffix the Excel fixture has an XLSX suffix. This gives no evidence about opening the binary XLS format.

| Suite argument      | Workbooks | Reference records | Eligible cases | Eligible spills |
| ------------------- | --------: | ----------------: | -------------: | --------------: |
| fast-formula-parser |        10 |             1,470 |          1,465 |               0 |
| gnumeric            |        14 |             1,969 |          1,960 |               0 |
| hyperformula        |       360 |             4,743 |          4,491 |              14 |
| ironcalc            |       224 |            72,689 |         72,678 |             306 |
| ironcalc-unit       |       171 |             1,789 |          1,767 |             201 |
| libreoffice         |       514 |            12,060 |         11,454 |             403 |
| poi                 |        29 |             3,182 |          3,178 |              38 |
| univer              |       474 |             5,856 |          5,523 |             634 |
| All suites          |     1,796 |           103,758 |        102,516 |           1,596 |

The fixed denominator excludes 1,242 cases under the [published method](https://github.com/GRID-is/spreadsheet-benchmark/blob/7b6278e39e38453a0420d5c0b3786ca860f3064d/METHOD.md). The published scoring rule also counts skipped cases in a workbook when an engine fails to load it. Keep those denominators separate. Most eligible cases come from IronCalc, so compare suites individually. One spill case covers its entire output rectangle.

## Compare original workbooks with the Excel copies

Use `sources` to check whether Dattum can open the same workbook before and after the benchmark conversion. It runs the product decoder in a separate process with a one-minute limit per file. The report keeps the two outcomes paired, including warnings and editing restrictions. A rejection labelled corrupt is a diagnosis by this build of the reader. Check the original independently before concluding the file is damaged.

| Source family                                                     | Original files                      | Compared with the Excel copy |
| ----------------------------------------------------------------- | ----------------------------------- | ---------------------------- |
| IronCalc                                                          | 224 XLSX                            | All 224                      |
| Apache POI                                                        | 3 XLSX and 26 XLS                   | 3 XLSX                       |
| Gnumeric                                                          | 3 XLSX and 11 XLS                   | 3 XLSX                       |
| LibreOffice Calc                                                  | 514 Flat OpenDocument sheets        | Excel copies only            |
| fast-formula-parser, HyperFormula, IronCalc unit tests and Univer | 1,015 workbooks generated from code | Excel copies only            |

The 37 original BIFF files and 514 FODS files participate in the provenance checks. They have no direct Dattum read in this experiment. FODS is a single XML document. An ODS package needs separate tests. Generated workbooks have no original spreadsheet. The file report includes 93 files with no eligible formula cases, of which 13 have no recorded cases at all. These counts leave the 102,516 eligible Excel cases unchanged.

### Get the pinned originals

Start with the GRID checkout above and a separate, empty directory for the original sources. Run the following in Bash from Dattum's repository. These setup commands fetch only the selected Git history and required files. Inspect the [upstream notices](https://github.com/GRID-is/spreadsheet-benchmark/blob/7b6278e39e38453a0420d5c0b3786ca860f3064d/THIRD-PARTY-NOTICES) before redistributing any input.

```bash
export DATTUM_SOURCES_DIR="$HOME/standards/original-workbooks"
mkdir -p "$DATTUM_SOURCES_DIR"
(
  set -e
  for suite in poi gnumeric ironcalc libreoffice
  do
    dest="$DATTUM_SOURCES_DIR/$suite"
    manifest="$DATTUM_GRID_DIR/suites/$suite/manifest.json"
    upstream=$(node -p 'require(process.argv[1]).upstream' "$manifest")
    commit=$(node -p 'require(process.argv[1]).commit' "$manifest")
    npm run --silent bench:compatibility -- paths "$suite" > "$dest.paths"
    mkdir "$dest"
    git -C "$dest" init -q
    git -C "$dest" remote add origin "$upstream"
    git -C "$dest" config remote.origin.promisor true
    git -C "$dest" config remote.origin.partialclonefilter blob:none
    git -C "$dest" fetch --no-tags --filter=blob:none --depth=1 origin "$commit"
    git -C "$dest" sparse-checkout set --no-cone --stdin < "$dest.paths"
    git -C "$dest" checkout --detach "$commit"
  done
)
```

The `paths` command prints literal paths for a single source. Keep that list local too. You can use full checkouts at the same revisions. The check verifies the scoped Git tree, expected additional files and SHA-256 digests of the selected paths and bytes. Use clean source folders, including the Git index. The runner reads the local files without fetching anything or running code from the original projects.

### Inspect a run

```bash
npm run --silent bench:compatibility -- sources poi > ../poi-files.json
npm run --silent bench:compatibility -- sources > ../source-files.json
```

1. Open [Excel compatibility](http://localhost:5173/demos/benchmarks/#excel) and choose **Open summary**. Select the local JSON file.
2. Select **Apache POI**. Check the XLS and XLSX rows separately. The dash marks a route with no direct test. A zero means the reader attempted the files and opened none.
3. Expand **Import outcomes** to see how each group fared on the two reads. Expand **Source revisions and licenses** for the exact upstream revisions. Choose **Show reference** to return to formula case counts.

To publish a clean aggregate in a static build, set `DATTUM_SOURCES_SAMPLE="$PWD/../source-files.json"` when running `npm run build`. The **Compare originals** button requests the validated, same-origin report on demand. Leave the variable unset to omit the asset. Do not copy upstream data or private case reports into the application.

### Check the answers inside the original files

Use the same pinned offline Python environment as **Run Excel comparisons**. Add `--assertions` to check the original workbooks against the recorded Excel values. An original XLSX can supply calculation inputs to the independent extractor even if Dattum's file reader rejects the workbook.

```bash
npm run --silent bench:compatibility -- sources poi --assertions > ../poi-answers.json
npm run --silent bench:compatibility -- sources --assertions > ../source-answers.json
```

Open the aggregate with **Open summary**. Select **Apache POI** and scroll to **Formula evidence**. Each row identifies the source of the answer used for comparison. Change **Compare answers** to see how Dattum calculates the same inputs before and after Excel resaved the file. **Formula details** explains type differences, unsupported functions and unavailable answers. The report can also be supplied through `DATTUM_SOURCES_SAMPLE` at build time.

| Comparison                   | What it measures                                                                                               |
| ---------------------------- | -------------------------------------------------------------------------------------------------------------- |
| Excel vs source              | Excel’s typed result against the original test literal or historical cache                                     |
| Dattum on original vs source | Dattum calculating the original projected cells against that answer                                            |
| Dattum on copy vs source     | Dattum calculating the Excel projection against the original answer, requiring any expected literal to survive |
| Dattum on copy vs Excel      | The same calculation against the independently typed Excel result                                              |
| Original cache vs Excel      | How often the two saved results agree, regardless of authored test expectations                                |

**What counts as an answer.** For the three POI XLSX inputs, Dattum checks the row markers, formula and a literal expected cell. The layout rules follow the pinned XSSF tests for [operators and functions](https://github.com/apache/poi/blob/6327f056ba3cfdae326a0261a236460592b80f5c/poi-ooxml/src/test/java/org/apache/poi/xssf/usermodel/TestFormulaEvaluatorOnXSSF.java), [matrix formulas](https://github.com/apache/poi/blob/6327f056ba3cfdae326a0261a236460592b80f5c/poi-ooxml/src/test/java/org/apache/poi/xssf/usermodel/TestMatrixFormulasFromXMLSpreadsheet.java) and [multiple sheets](https://github.com/apache/poi/blob/6327f056ba3cfdae326a0261a236460592b80f5c/poi-ooxml/src/test/java/org/apache/poi/xssf/usermodel/TestMultiSheetFormulaEvaluatorOnXSSF.java). This reads expected cells and uses Dattum's comparison rules. It does not execute POI tests or reproduce POI's ignore lists. IronCalc and Gnumeric provide historical cached results here. Their original producers may have used Excel too. The Gnumeric workbook summaries are separate upstream checks.

**What is compared.** Every eligible case belongs to its original format. BIFF, FODS and generated cases remain in the denominator even where direct answers are unavailable. The input comparison covers all typed cells, expanded formula text, reference shape, date system and sheet order across the workbook. Defined names, tables, external links and additional calculation settings can leave the comparison uncertain. A change to any projected input affects the whole workbook's input label. Target expression changes are also counted separately. A projected match does not establish full workbook equivalence.

The engine recalculates original and saved cells with cache controls. It blocks dependent reads of unverified array outputs from either input. Compare single-cell array caches independently. Multi-cell anchors do not establish an array result. Missing evidence, unsupported expressions and interrupted files remain unscored. Exact, tolerance and mismatch counts have the same meaning as in the main replay. A shared source and two identical projections can produce identical results, so never add these figures to the main score.

### Check LibreOffice's original rules

Add `--calc` to an assertion run that includes LibreOffice. This optional developer check needs a local LibreOffice installation and the offline Python environment above. Set `DATTUM_SOFFICE` to the executable if `soffice` is unavailable on your path.

```sh
export DATTUM_SOFFICE=/path/to/soffice
npm run --silent bench:compatibility -- sources libreoffice --assertions --calc > ../calc-checks.json
npm run --silent bench:compatibility -- sources --assertions --calc > ../all-source-checks.json
```

Open either summary, select **LibreOffice Calc**, then go to **Calc expectations**. Switch **Result from** between the Excel recording and Dattum's calculation on the converted XLSX. **Compare both results** shows where both passed, where they disagreed and how often one or both could not be checked. **Case details** explains exclusions. Without `--calc` the runner needs no office application.

The read-only extractor checks the pinned Flat OpenDocument sheets at the exact GRID coordinates. It checks the following evidence separately.

- **Literal survival** requires a typed expected value in B that survives conversion unchanged. A formula, matrix output or missing value in the copy cannot substitute for that literal.
- **Value and type** reports exact results, additional matches within GRID's tolerance and differences. These counts exclude predicate cases. An unsupported or unverified calculation stays unscored.
- **Original Calc rules** evaluate ordinary equality, `ROUND` or [ROUNDSIG](https://help.libreoffice.org/latest/en-GB/text/scalc/01/func_roundsig.html) at the source precision. Only typed numbers and, for equality, nonempty XML-compatible text are eligible. Text that cannot be represented in XML can still be compared by type and value. The separate ISERROR check needs an observed error value. A string spelling an error fails. Unsupported calculations, internal limits, cycles and ambiguous NAME errors cannot establish a pass.

The runner sends fresh comparison sheets with fixed expressions, scalar operands, row identifiers and control cases to a temporary Calc profile. It records the Calc version and stops on a failed control or incomplete reply. It never opens the supplied files in LibreOffice or runs their expressions there. A saved pass flag in the original file has no weight in these results.

This diagnostic evaluates the Excel copy. It establishes neither equivalent OpenFormula translation nor native product support for FODS or ODS. Keep a difference as a lead to investigate. The source assertion, conversion, Excel settings and calculation engine can each affect the result.

## Verify interrupted opens

Use the [spreadsheet walkthrough](../usage/workbooks.md#recover-from-an-interrupted-open) or run a focused check with the same Chromium setup as the [release checks](release-checks.md).

```sh
npm run test:recovery
```

This command uses only local synthetic workbooks. For a release, `npm run test:contents` includes the picker journey and `npm run test:packed` runs the worker checks against freshly installed tarballs. Keep the eight-suite `replay` and `sources --assertions --calc` commands separate. No interrupted file contributes a formula result.

| Check           | Evidence                                                                                                                                                                                                                                                                                                                                                            | Limits                                                                                                                                                                                     |
| --------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| Workspace tests | Gate module load, byte read, decode and session handoff. Cancel, replace, switch, close, create or dispose, then settle the old request both ways. Check history, revisions, dirty cells and original bytes.                                                                                                                                                        | Controlled promises and test doubles. The browser can continue a cancelled read.                                                                                                           |
| Worker tests    | Check worker startup, message delivery, cancellation, timeout, disposal and a successful retry. Count worker termination after 20 cancelled jobs.                                                                                                                                                                                                                   | The unit tests control worker events.                                                                                                                                                      |
| Browser codec   | Open [edited-output.xlsx](../../packages/xlsx/fixtures/edited-output.xlsx). Test a truncated ZIP, a missing sheet part and an incomplete worksheet. Each returns `corrupt`. A 32 MiB plus one byte buffer returns `limit` before worker creation. Cancel and time out a 50k-row import using the public options. Reopen a Calc fixture after each of the six cases. | Real workers, offline, with a 1 ms deadline for the timeout case. Refusal alone does not establish damage to an arbitrary file.                                                            |
| Spreadsheet     | Use File → Open XLSX while offline after the codec loads. Keep a draft, selection, caret, scroll, undo, redo and the exact download. Check cancellation, retry and an import that finishes during editing.                                                                                                                                                          | Desktop and 375px Chromium. A delayed file read, a held reply and a controlled clock make the default timeout reproducible. The narrow check taps buttons and uses a double-click to edit. |

The controls and their origins are in [Synthetic XLSX inputs](../../packages/xlsx/fixtures/README.md). The three incomplete files exist only in the test process. The saved Dattum control was checked in LibreOffice Calc with Stock A1 equal to Coffee, Orders B2 equal to 17 and Orders C2 recalculating to 34. The next valid file comes from Calc. Items C2 is 12 and D2 has the saved result 24. This checks recovery for these examples. It does not establish formula or format conformance.

## Attribution and scope

The counts summarize the GRID Spreadsheet Benchmark v1, published by GRID on 10 November 2026. We grouped its [report records](https://github.com/GRID-is/spreadsheet-benchmark/tree/7b6278e39e38453a0420d5c0b3786ca860f3064d/reports/grid-19.0.0) by suite, reference eligibility and spill range. The upstream reports are licensed under [CC BY 4.0](https://creativecommons.org/licenses/by/4.0/). The benchmark code uses the [Apache License 2.0](https://github.com/GRID-is/spreadsheet-benchmark/blob/7b6278e39e38453a0420d5c0b3786ca860f3064d/LICENSE). Workbooks and their contents retain their [individual licenses and notices](https://github.com/GRID-is/spreadsheet-benchmark/blob/7b6278e39e38453a0420d5c0b3786ca860f3064d/THIRD-PARTY-NOTICES). Keep all case-level output local. A suite's inclusion does not imply endorsement.

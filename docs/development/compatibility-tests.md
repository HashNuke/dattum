# Check the external Excel reference set

Use the [GRID Spreadsheet Benchmark v1](https://github.com/GRID-is/spreadsheet-benchmark/tree/7b6278e39e38453a0420d5c0b3786ca860f3064d) for a fixed set of workbooks recalculated by Excel for Windows 16.0 build 20527. This inventory establishes which test cases are available. It gives no reader, calculation or round-trip score.

## Run locally

Install the repository dependencies with `npm ci`. Use Git, Node.js and the `bzip2` command. Keep the upstream checkout outside the Dattam worktree. For browser checks, [set up Chromium](benchmarks.md#comparing-presentation-paths) with `npx playwright install chromium` or set `DATTAM_CHROMIUM` to an existing executable. Once the source files, dependencies and browser are available the checks run offline.

```sh
export DATTAM_GRID_DIR="$HOME/standards/grid-benchmark"
git clone https://github.com/GRID-is/spreadsheet-benchmark.git "$DATTAM_GRID_DIR"
git -C "$DATTAM_GRID_DIR" checkout --detach 7b6278e39e38453a0420d5c0b3786ca860f3064d
npm run --silent bench:compatibility -- inventory > ../formula-inventory.json
npm run --silent bench:compatibility -- inventory poi libreoffice > ../two-suites.json
npm test -- apps/playground/inventory/external
npm run test:compatibility
```

The inventory reads the local checkout indicated by `DATTAM_GRID_DIR`. It verifies the revision, the benchmark's model code, its dependencies, the catalogue, the manifests, the compressed reference records and every Excel file in each selected suite. The digest covers relative UTF-8 paths in byte order and file hashes. It then imports the pinned upstream classifier locally to obtain the exclusion reason. No upstream dependency installation is needed. The classifier's pass and fail results and competitors' answers stay out of Dattam's reports. Data is read only after the checksum for its group matches. Return to an unchanged checkout if it fails.

The unit tests include the complete inventory when the variable is set. Otherwise the tests that require upstream files are skipped. To exercise a freshly generated full summary through the browser as well, supply its path in `DATTAM_GRID_REPORT` when running the final command.

## Read the report

Run `npm run dev` and open the local playground at `/demos/benchmarks/#excel`, or choose **Excel compatibility** in the benchmark playground. Use **Open summary** for the JSON output above. The page checks the version, source, reference engine, build metadata, suite identities and totals. Earlier revisions or locally changed builds are labeled separately. The **Test suite** control filters the table and command. **Show reference** returns to the complete inventory.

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

## Attribution and scope

The counts summarize the GRID Spreadsheet Benchmark v1, published by GRID on 10 November 2026. We grouped its [report records](https://github.com/GRID-is/spreadsheet-benchmark/tree/7b6278e39e38453a0420d5c0b3786ca860f3064d/reports/grid-19.0.0) by suite, reference eligibility and spill range. The upstream reports are licensed under [CC BY 4.0](https://creativecommons.org/licenses/by/4.0/). The benchmark code uses the [Apache License 2.0](https://github.com/GRID-is/spreadsheet-benchmark/blob/7b6278e39e38453a0420d5c0b3786ca860f3064d/LICENSE). Workbooks and their contents retain their [individual licenses and notices](https://github.com/GRID-is/spreadsheet-benchmark/blob/7b6278e39e38453a0420d5c0b3786ca860f3064d/THIRD-PARTY-NOTICES). Keep all case-level output local. A suite's inclusion does not imply endorsement.

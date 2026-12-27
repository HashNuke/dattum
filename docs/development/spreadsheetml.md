# Inspect the SpreadsheetML schemas

The development inventory answers a narrow question. Given the same four [ECMA-376 fifth edition archives](https://ecma-international.org/publications-and-standards/standards/ecma-376/), which definitions, restrictions and references occur in their XML schemas? It does not open or validate a user workbook.

## Reproduce the report

Start at the repository root with dependencies installed. Save the original ZIPs from the links in [ecma.json](../../apps/playground/inventory/ecma.json) outside this checkout with their original file names. Keep the four volumes together. Part 3 contains compatibility rules in prose and has no XSD archive.

```sh
export DATTUM_XSD_DIR="$HOME/standards/ecma-376"
npm run inventory:xlsx -- "$DATTUM_XSD_DIR" --check
npm run --silent inventory:xlsx -- "$DATTUM_XSD_DIR" > "$DATTUM_XSD_DIR/report.json"
npm test -- apps/playground/inventory apps/playground/src/compatibility.test.ts
```

The generator checks the SHA-256 of every volume before opening it. A missing file, changed digest, unexpected archive name or count mismatch stops the command. The first command compares the generated browser sample with the committed JSON. The second emits all records to a local file. With the environment variable set, the tests compare two full generations as well. When the variable is unset the tests use small synthetic schemas and skip full regeneration. A configured directory with missing archives fails the test.

| Volume                       | Publication | XSD files | XSD nodes |
| ---------------------------- | ----------- | --------: | --------: |
| 1 · Strict                   | 2016-12     |        21 |    13,202 |
| 2 · Packaging, both dialects | 2021-12     |         4 |        89 |
| 3 · Markup compatibility     | 2015-12     |         0 |         0 |
| 4 · Transitional             | 2016-12     |        26 |    14,604 |

## Read a definition

The report has four collections.

- `sources` identifies the volume, byte hash and independent counts.
- `schemas` contains files with a target namespace and structural nodes. Each node ID incorporates the volume digest, part, file, namespace and path. Sibling positions distinguish anonymous declarations and repeated local names. Follow `parent` to see enclosing choices and cardinality. A constraint on a child alone cannot describe every permitted occurrence.
- `references` links the declaring node to a target by expanded name and symbol category. `builtin` denotes the XML Schema namespace. `unresolved` means the target is outside the indexed declarations. The current report has 15,087 references including 14 unresolved XML and Dublin Core references. The command performs no network lookup.
- `extensions` associates each qualified SpreadsheetML extension-list declaration with its owning type, node ID and source path.

For example, find the global `CT_Sheet` complex type in Part 4 `sml.xsd`. Its required `r:id` refers to an attribute named `id` in the relationships vocabulary. Following that reference yields the type `ST_RelationshipId`. Inspect the file's namespace before comparing that name to Part 1.

## Review compatibility requirements

Start with the same four ZIPs. These local developer tools use Python 3.11 or later and uv. Python and the standards files stay out of the workbook reader and writer. The first run may download the two pinned PDF engines. Add `--offline` to `uv run` once they are cached.

```sh
tools=apps/playground/inventory/prose
export PYTHONDONTWRITEBYTECODE=1
uv run --with pypdfium2==5.16.1 --with pypdf==7.4.2 python -m unittest discover -s "$tools"
uv run --script "$tools/ledger.py" "$DATTUM_XSD_DIR" > "$DATTUM_XSD_DIR/pages.jsonl"
uv run --script "$tools/part_three.py" "$DATTUM_XSD_DIR" > "$DATTUM_XSD_DIR/clauses.json"
uv run --script "$tools/requirements.py" "$DATTUM_XSD_DIR" > "$DATTUM_XSD_DIR/decisions.json"
```

`ledger.py` compares physical page counts independently with PDFium and pypdf. It checks every archive and PDF digest, the embedded supplement inventory and bookmark targets before printing the complete report. Pass `--check` to omit output. Page IDs include the archive and document digests. The 6,730 page records include ten with no extracted text. The 5,456 bookmark targets can share pages. Cues such as a modal verb help find text to read. A count of cues says nothing about feature coverage.

Part 3 has no PDF bookmarks. `part_three.py` checks both extractions against the printed contents and [manual locations](../../apps/playground/inventory/prose/part-three.json). There are 41 printed entries and seven additional numbered terms. `page` counts physical PDF pages starting at one. `folio` identifies the printed page. The two line numbers count the raw lines from the corresponding extractor, including blank lines.

`requirements.py` checks the [review catalog](../../apps/playground/inventory/prose/review.json) against that same source. Each entry has the start page, clause and a permanent key. Its line range is inclusive. Local spans use one-based PDFium lines and zero-based, half-open character offsets. Within a page, follow the spans in order. A shared `block` connects an example, note or other explanation across lines and pages. An empty `rules` list leaves the text locatable for review. The checker rejects missing reviewed occurrences, a rule starting in a heading, boundaries that move between clauses, unassigned normative body text and changed extraction output. Keep the full reports in your local source directory.

### Reproduce a reader example

In the **Open an XLSX file** demo, open [stock.xlsx](../../packages/xlsx/fixtures/stock.xlsx). Expand **Developer details → Fixture verification → Standard clauses**. Select Part 3, clause 9.4 and entry `MCE-050`. The start of §9.4 is on physical page 27. This occurrence refers to page 28, lines 3–5. An unmet requirement on a discarded branch stays inactive. The same requirement on a selected branch or active alternative stops the import, even when that alternative has no eligible choice.

```sh
npm test -- apps/playground/inventory/prose/reader.test.ts -t MCE-050
npm test -- apps/playground/inventory/prose/reader.test.ts apps/playground/src/prose-evidence.test.ts packages/xlsx/markup
```

The first command runs just the linked examples for both dialects. The second includes source identity, case roster, package and worksheet tests. The original review records the questions known at review time. It keeps its historical `deferred` field. [Reader examples](../../apps/playground/inventory/prose/reader.ts) track the current disposition of each key. The panel links to tests in this checkout. It cannot tell whether a test ran or whether the workbook you opened satisfies a requirement.

| Disposition             | Entries | What to check                                                                          |
| ----------------------- | ------: | -------------------------------------------------------------------------------------- |
| Paired reader examples  |      39 | Compare each control and variation with explicit events or an error code.              |
| Limited reader examples |      12 | Check the scope note for missing contexts and interpretations.                         |
| Dattum policy           |       1 | MCE-055 refuses unmet requirements on ordinary active elements. Compare §§9.1 and 9.4. |
| Review only             |       2 | MCE-011 concerns editorial guidance. MCE-031 concerns the host profile.                |
| Deferred                |       1 | MCE-002 still needs the exact editions of the referenced XML standards reviewed.       |

The examples exercise how a reader reacts to input, including some producer rules. They do not measure producer conformance. The trace compares worksheet element names, retained properties, leaf text and typed diagnostics for the tested cases. The extension tests check that opaque content stays outside the application callbacks. Data-only copies omit extension content. Original downloads retain it. [Reviewed edited copies](#verify-edited-copies-against-the-original-parts) preserve the specific accepted extensions and refuse unknown layouts. See the [independent comparison](release-checks.md) for a file where readers select different values.

To add a case, keep its permanent key and give the control and the variation independent expected outcomes in [reader.test.ts](../../apps/playground/inventory/prose/reader.test.ts). Change one relevant condition at a time. Review both source indexes before updating their digests. The release checks require every catalog key to have a disposition and every example link to have executable cases. A change to the review text or its locations requires a fresh review.

Part 1 §10 designates `extLst` as an extension point. The schema report's `extensions` field links 68 local declarations in each dialect of SpreadsheetML to an owner, a path and a node ID. The join uses the qualified element name and qualified extension-list type. Inspect the permitted parent and child sequence separately. The Part 3 §8 example in the browser shows the worksheet declaration. These links establish where to look for extension content. They do not prove that editing preserves it.

The remaining volumes have a page inventory only. Comparisons with later ISO editions need their own source pins, review and tests. Never carry a passed check across source or artifact hashes.

## Update an example

After changing the sample selection or presentation data, regenerate the summary and rerun the checks.

```sh
npm run inventory:xlsx -- "$DATTUM_XSD_DIR" --update
npm run inventory:xlsx -- "$DATTUM_XSD_DIR" --check
git diff -- apps/playground/src/schema-summary.json
```

For a new source revision retain the previous source identity and results separately. Recount each file independently. The `counts` digest covers the UTF-8 compact JSON array ordered by file name. Each row holds the file name and raw XSD counts of element, attribute, simpleType, complexType and enumeration nodes in that order. Include local declarations and references. Check the total of all XSD nodes independently too.

The totals include other Office vocabularies. Some requirements exist only in prose, including Part 3. Other editions, implementation differences, extensions, application behavior and worksheet fidelity need separate evidence. See [the fixture example](../usage/workbooks.md#compare-declarations) and [workbook release checks](release-checks.md#reproduce-the-workbook-exercises).

## Check an imported workbook

Rebuild the two synthetic inputs with `python3 packages/xlsx/fixtures/dialects.py`. The [fixture register](../../packages/xlsx/fixtures/README.md#dialect-pair) identifies their hashes, expected values, creator and separate verification steps. Use `npm test -- packages/xlsx` to check the original XML, relationship types, owner-relative resolution, matching dialects, cell values and negative cases.

Set `DATTUM_OUTPUT` to an existing scratch directory and run `npm run test:xlsx` with Chromium available. The browser test opens the Strict input, edits B1, attempts to open a contradictory workbook, verifies that undo still works, restores the edit and downloads the unchanged original and an explicitly converted data-only copy. It compares original bytes and reopens the converted file offline. The file retained as `strict-copy.xlsx` is the **Transitional** output of this exercise. The separate `strict-retained.xlsx` copy has Strict markup. Both copies contain two SpreadsheetML parts and three package parts.

To verify these cases independently, inspect the raw XML before opening a file in a spreadsheet application.

1. Unzip the nested schema archives specified by the source pins into separate directories. Preserve each archive's relative file names for XSD imports. Use Part 2 for both dialects.
2. With a namespace-aware XML Schema validator, validate `[Content_Types].xml` against `opc-contentTypes.xsd`, and the two relationship parts against `opc-relationships.xsd`. Resolve the unique officeDocument target. Check that the relationship type and the workbook root namespace identify the same dialect.
3. Check each sample's workbook, worksheet, styles and shared strings directly against Part 1 `sml.xsd` for Strict and Part 4 `sml.xsd` for Transitional. Each workbook must fail against the other dialect. The data-only conversion includes just the workbook and worksheet in addition to the three package parts.
4. Check the original ZIPs separately with the Open XML SDK. Its reader may present normalized XML. Keep the raw namespace checks independent of SDK validation.
5. Open the converted file in Calc. B1 should be 14 and C1 should calculate 28. After changing B1 to 18, C1 should calculate 36. E1 is 0.125 with its percent style removed. Check A2 and B2 against the literal text in the source files. Repeat in Excel before claiming Excel results.

These steps describe the synthetic pair. Other packages can include many additional parts with their own schemas, relationship rules and extension processing.

### Verify hidden sheets independently

The [worksheet visibility walkthrough](../../apps/playground/visibility-scenario.ts)
checks the main editor and workbook demo in Chromium. It loads the Strict and
Transitional links fixtures and a separate LibreOffice file offline. The
checks compare tab order, selection after Undo and Redo, current and original
counts, cached values, hidden names in the chooser and exact downloaded bytes.
They cover a 320-pixel phone and desktop. The starter workbook also exercises
keyboard navigation in a landscape viewport.

To reproduce the file case by hand, open the links fixture on Catalog.
Show Rates. Catalog remains active. Close Import details if it is open,
select the Rates tab and check C2 for 10. Undo moves to Orders.
Redo puts Rates back before Orders. The original still includes the hidden
Rates and veryHidden Internal worksheets. The Calc fixture has one hidden
sheet and the saved value 6 in Rates C2. Showing the last hidden tab must
leave the original warning and the edited-copy restriction intact.

Use the [five controls](../../packages/xlsx/fixtures/README.md#hidden-worksheet-controls) and the [interactive walkthrough](../usage/workbooks.md#try-a-workbook-with-hidden-sheets). Set `DATTUM_OUTPUT` to an existing scratch directory and run `npm run test:contents`. The two `hidden-original-*.xlsx` files must match the corresponding `hidden-links-*.xlsx` inputs byte for byte. This verifies the original bytes only. Generating new files with hidden sheets needs a separate test.

| Check                                     | Expected observation                                                                                                                                                           |
| ----------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| Workbook XML                              | Physical order Rates, Orders, Internal, Catalog. The respective states are hidden, omitted, veryHidden and visible. `activeTab="3"` opens Catalog.                             |
| Dattum with `includeHiddenSheets`         | All four sheets and their cached formulas are present. Only Orders and Catalog appear in normal navigation. Editing Orders B2 makes both visible results stale.                |
| Dattum without opt-in                     | Opening either file fails with `unsupported`. A hidden row, column or first window remains unsupported even with opt-in.                                                       |
| External recalculation                    | In Calc, change Orders B2 from 5 to 8. Rates C2 should become 16, Orders C2 should become 15 and Catalog C2 should become 27. Internal C2 stays 14.                            |
| Independent resave                        | Inspect the state in the resaved workbook XML before assessing fidelity. Calc 26.2.7.3 changed veryHidden to hidden in both dialects. Keep separate results for desktop Excel. |
| Native pivot with hidden source or report | The grid retains the stored cells. The reader omits report reconstruction and blocks rewritten downloads.                                                                      |

An empty `workbookProtection` element has inactive lock flags by default. Active or unrecognized workbook locks and sheet, objects or scenarios flags prevent imports containing hidden sheets. This check covers the named flags only.

## Verify edited copies against the original parts

Start with the [Orders example](../usage/workbooks.md#keep-formatting-when-editing-imported-values). Reproduce the worker and browser checks from the repository root.

```sh
npm run build:packages
npm test -- packages/xlsx/preserve-output.test.ts packages/xlsx/preserve-worker.test.ts apps/playground/src/preserved-copy.test.ts apps/playground/src/edited-copy.test.tsx
export DATTUM_OUTPUT="$(mktemp -d)"
npm run test:contents
ls "$DATTUM_OUTPUT"/{number,typed}-{dialect,metadata}-{strict,transitional}.xlsx
```

The [browser scenario](../../apps/playground/preserve-scenario.ts) compares uncompressed entries using the original XML and independently specified changes. The "number" copies change B1 to 8. The "typed" copies change D1 to false and E1 to 0.25, leaving B1 at 5. All eight keep C1's formula text, remove its saved result and add a full-calculation request after the sheet list. Compare the other five parts byte for byte after expansion. ZIP metadata and compression can change. Also verify the unchanged download against the entire original.

1. For the plain samples, validate the seven base XML parts in each file as described above. Keep the two dialects separate. For the Office variants, raw base schemas alone will reject annotations. For these fixtures only, a base reader skips the unselected location choice and ignorable revision pointer. Remove the corresponding compatibility declarations and ignored attributes on the view, worksheet, row, format and font records in a separate validation copy. Keep extension lists. Record which parts required processing.
2. Run the [Open XML SDK checks](release-checks.md#check-xlsx-with-the-open-xml-sdk) on the actual downloads. Verify the Strict relationship indicators, the formula and the absence of the old numeric result. A separate [SDK-generated fixture](../../packages/xlsx/fixtures/sdk-orders.xlsx) covers a Transitional producer with a default XML content type. See the [fixture recipe](../../packages/xlsx/fixtures/README.md).
3. Open each original download in an isolated spreadsheet application. Check the initial display before forcing recalculation. In Calc 26.2.7.3 the number copies displayed 16 in C1 and 12.50% in E1. The typed copies showed 10 and 25.00% in an English locale. A negative control changing B1 alone in the original XML left 10 until full calculation. Record application version, prompts and both observations. Independent Excel verification remains open.

The worker first reimports the original and compares the committed snapshot. A separate check on the original package relationships, storage and physical XML must succeed before a rewrite. A new accepted element or relationship needs a placement rule, a positive control and an independent refusal case. Check unedited owners, count and index consistency, formula dependencies, possible stale results and retained private content. Reopen the result and compare it with the edited snapshot. An unknown dependency, unsupported edit or failed verification must yield no bytes. The base reader, inspector, data-only writer and preservation worker have separate acceptance criteria.

### Check a label used on multiple sheets

Use the [product example](../usage/workbooks.md#change-one-repeated-product-name) to check one edit at a time. Run the focused cases with `npm test -- packages/xlsx/shared-plan.test.ts packages/xlsx/preserve-shared.test.ts packages/xlsx/preserve-verification.test.ts`. The same `test:contents` run above saves four more files matching `labels-{split,merge}-{strict,transitional}.xlsx`.

The [product scenario](../../apps/playground/shared-scenario.ts) compares all eight decompressed parts with [the input fixtures](../../packages/xlsx/fixtures/README.md) and explicit edits. Check the following expectations separately in both dialects.

| Edit on Orders    | Shared labels in stored order    | Orders A1 to A3 | Catalog A1 to A3 |
| ----------------- | -------------------------------- | --------------- | ---------------- |
| Original          | Coffee, Tea, Cocoa, Water        | 0, 0, 1         | 2, 3, 0          |
| A1 becomes Mocha  | Coffee, Tea, Cocoa, Water, Mocha | 4, 0, 1         | 2, 3, 0          |
| A3 becomes Coffee | Coffee, Water, Cocoa             | 0, 0, 0         | 2, 1, 0          |

Each file still has six references. The stored spelling of Water, `W&#97;ter`, survives the move. The user edits one cell on Orders. The writer updates both worksheet parts to remove three saved formula results on Orders and two on Catalog. The workbook requests a full recalculation. Apply the raw schemas and SDK checks above to the actual downloads. Open each in a fresh Calc session. On open and after recalculation expect 10, 16 and 12 in Orders C1 through C3, 6 and 8 in Catalog C1 and D1, and 12.50% in Orders E1 in an English locale. Check the six visible labels against the table. Desktop Excel verification remains open.

## Check ordinary worksheet exports

Run `npm run build:packages` first. The following command generates twelve synthetic files in a **new** temporary directory. Eight use ordinary worksheets, two contain named tables and two add a PivotTable. It checks each part against an independent list of expected namespaces, MIME types and relationship targets. ZIP timestamps vary. The default writer's decompressed part hashes are pinned by `writer-baseline.test.ts`.

```sh
node --import tsx --input-type=module <<'JS'
import { mkdtempSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { salesTable } from "./apps/playground/src/sales-table.ts";
import { tableSample } from "./packages/xlsx/table-sample.ts";
import { writerSample } from "./packages/xlsx/writer-sample.ts";
import { checkWriterDialect } from "./packages/xlsx/writer-contract.ts";
import { encodeXlsx } from "./packages/xlsx/src/export.ts";

const output = mkdtempSync(join(tmpdir(), "dattum-writer-"));
for (const epoch of [1900, 1904]) {
  const book = writerSample(epoch);
  for (const mode of ["data-only", "formatted"]) {
    for (const dialect of ["strict", "transitional"]) {
      const bytes = encodeXlsx(book, mode, undefined, dialect);
      checkWriterDialect(bytes, dialect);
      writeFileSync(join(output, dialect + "-" + mode + "-" + epoch + ".xlsx"), bytes);
    }
  }
}
for (const dialect of ["strict", "transitional"]) {
  const bytes = encodeXlsx(tableSample(), "formatted", undefined, dialect);
  checkWriterDialect(bytes, dialect);
  writeFileSync(join(output, dialect + "-tables.xlsx"), bytes);
}
const model = salesTable();
const book = model.editor.getWorkbook();
const report = {
  source: "SalesData",
  sheetId: "summary",
  revision: book.revision,
  definition: model.getSnapshot().pivot.definition,
};
for (const dialect of ["strict", "transitional"]) {
  const bytes = encodeXlsx(book, "formatted", report, dialect);
  checkWriterDialect(bytes, dialect);
  writeFileSync(join(output, dialect + "-pivot.xlsx"), bytes);
}
model.dispose();
console.log(output);
JS
```

Apply the raw schema and SDK steps above. Start with the eight ordinary samples. Each data-only package contains six parts. Each formatted package adds styles. Verify the following in a separate spreadsheet application. Open each original, check for repair prompts, recalculate and edit B1. Record the application version and any discrepancies.

| Check on Tea 茶 | Expected result                                                                                                                                        |
| --------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------ |
| A1, A3 and B3   | Two spaces before and after Café 東京, a newline between first and second, and literal `_x000D_`                                                       |
| A2 and B2       | The literal Strict and Transitional sheet namespace URLs, in that order, in both dialects                                                              |
| C1 and C2       | `=$B1*2` and `=SUM($B$1:B1)`. The package omits cached values and requests recalculation. Results are 10 and 5, then 28 and 14 after setting B1 to 14. |
| D1 and C3       | Boolean true and error `#N/A`                                                                                                                          |
| D3 and E1       | Serials 45352 or 43890 for the respective epochs and value 0.125. Formatted display is 2024-03-01 and 12.5%.                                           |
| Formatted only  | B1 bold, centered, blue text on a light peach fill with a blue outline on all four sides. E2 blank with format `0.0%`. A4 and B4 merged.               |

The supported border has identical edges. Strict uses `start` and `end` for the two direction-relative sides. Transitional keeps `left` and `right`. These files also exercise padded string values. Part 1 §18.4.12 discusses `xml:space`, but lxml 6.2.1 rejected that attribute on the sample's `t` element under both raw schemas. The samples omit it. Calc 26.2.7.3 preserved the whitespace. Check each application separately.

Calc opened the eight samples and passed these checks. **Calc Office Open XML** saved all eight as Transitional. Inspect the new package after saving. A reader that opens a Strict input may produce another dialect.

### Check both table samples

Validate all eleven parts per package. Trace the worksheet relationships to two table definitions. Check each definition's range, column labels, filter range and any calculated-column expression against the cells. Reopen each file and inspect the actual database ranges in Calc or the tables in Excel.

| Table     | Expected observations                                                                                               |
| --------- | ------------------------------------------------------------------------------------------------------------------- |
| SalesData | Sales!B4:D6 including the appended row. The amounts are 9 and 13.5. Enter 5 in B6 and recalculate. D6 becomes 22.5. |
| Inventory | Stock!A1:B3 with two spaces in the label `On  hand`. The table belongs to Stock.                                    |

Calc 26.2.7.3 recognized both ranges, exposed filter buttons and passed the edit check in both dialects. It saved the samples as Transitional and omitted `calculatedColumnFormula`. The worksheet retained its formulas. Check the original and the resave separately. The [table benchmark](benchmarks.md#sort-lists-and-calculate-table-columns) checks the fresh Dattum export at larger sizes.

### Check the native reports

Use the original twelve-part [synthetic Strict input](../../packages/xlsx/fixtures/pivot-strict.xlsx) and the separate [Calc input](../../packages/xlsx/fixtures/calc-pivot.xlsx) for reader checks. See [fixture provenance](../../packages/xlsx/fixtures/README.md#local-pivottable-inputs). These files use literal measures. Check native report behavior after changing E2 from 9 to 27 and refreshing.

For the writer, validate all fifteen parts in each generated report. Trace both owners of the cache definition, the records, source table and worksheet report. Use `npm test -- packages/xlsx/pivot-output.test.ts` for an independent expansion of the field dictionaries and indexed records. Use `node --import tsx apps/playground/check-pivots.ts` for the worker and download flow.

In Calc or Excel, verify an actual native report object with Region on rows, Product on columns, and Sum of Amount. Check that SalesData covers Sales!A1:E5 and the report covers Summary!A1:D5. Record repair prompts, application version and the following values.

| Action                        | E2 on Sales |                        D5 on Summary |
| ----------------------------- | ----------: | -----------------------------------: |
| Open, recalculate and refresh |           9 |                                 40.5 |
| Set C2 to 6 and recalculate   |          27 | 40.5 before a manual refresh in Calc |
| Refresh again                 |          27 |                                 58.5 |

Calc 26.2.7.3 identified a DataPilot and a database range in each writer sample. It passed these checks and saved both as Transitional. Desktop Excel and independent Strict authoring remain unverified. For local analysis and size checks, see [worksheet benchmarks](benchmarks.md#sort-lists-and-calculate-table-columns).

## Verify local package inspection

The reader and the optional inspector share the ZIP and package parsers. Only the inspector computes payload hashes and builds incoming and outgoing indexes. Run the package checks from the workspace root with the usual browser prerequisites.

```sh
npm test -- packages/xlsx apps/playground/src/inspection.test.ts apps/playground/src/file-contents.test.tsx
npm run test:packed
npm run test:xlsx
npm run test:contents
```

- **Archive.** Check all local headers and directory offsets before inflating. Exercise stored and deflated entries, descriptors with and without a signature, archive comments, missing data, header disagreement and CRC failure. The compound-document classifier checks directory evidence and stops before opening any stream.
- **Package.** Test relative targets, aliases, a missing owner, an unknown relationship type, an external link, a shared target, a cycle, an unlinked subtree, signature markers and a malformed manifest. Distinguish an empty part from a missing target. Hash the raw decompressed payload before interpreting the XML. Never follow external targets.
- **Distribution.** The installed-host check builds the ordinary and inspection entries independently and checks their declarations under NodeNext and Bundler. It opens a Calc file and a synthetic graph with 4,096 entries and 65,536 links under a network-blocking browser policy. The report size estimate counts typed buffers and label bytes. The browser test records when heap measurements are unavailable.
- **Interaction.** Use the [catalog walkthrough](../usage/workbooks.md#inspect-file-contents). The workbook demo checks cancellation, same-name replacement and paged keyboard access. The main worksheet checks nested dialog focus and both narrow and wide layouts. Set `DATTUM_OUTPUT` to an existing scratch directory to retain `catalog-copy.xlsx` from the workbook demo.
- **Independent checks.** Compare the source with the fixture hash in `catalog.test.ts`. Check the manifest and relationship parts against the packaging schemas. Check all five XML parts of the copy, including the Transitional workbook and sheet, and confirm the absence of the external target. Open both artifacts in Calc with updates and macros disabled. Require no prompt and the expected recalculated values of 10 and 28. Record any Excel observations separately.

### Check a streamed workbook

Use the [ZIP64 walkthrough](../usage/workbooks.md#check-the-storage-layout-before-downloading) or the `exerciseZip64` check in `npm run test:contents`. It covers a Python stream in the main sheet and the Apache example in the workbook demo. Both run offline after the page loads. The checks open a file, inspect it, change B1, undo and redo, attempt an incomplete replacement and verify the original download. They reopen the reviewed copy and compare the uncompressed parts against the independent Orders XML.

Set `DATTUM_OUTPUT` to an existing directory outside the checkout to keep `zip64-strict.xlsx` and `zip64-transitional.xlsx` for further checks. Inspect the downloaded packages with a second ZIP reader. Expect seven parts each. Only B1, the removed saved result in C1 and the recalculation setting in the workbook should differ from the original XML. Validate both packages with the matching schemas and the Open XML SDK. In Calc, check 8, 16 and 12.50% in B1, C1 and E1 on opening and after a full recalculation. Record desktop Excel results separately.

### Scope and resource limits

| Resource              | Current policy                                                                                                                        |
| --------------------- | ------------------------------------------------------------------------------------------------------------------------------------- |
| Compressed input      | 32 MiB                                                                                                                                |
| Expanded input        | 96 MiB per entry, 128 MiB total, maximum of 1 KiB or 500 times the compressed size per entry                                          |
| ZIP32 and ZIP64       | Up to 4,096 entries, name up to 1,024 bytes, central file header up to 65,535 bytes                                                   |
| Package relationships | 65,536 total, IDs up to 256 and types up to 2,048 UTF-16 code units                                                                   |
| Metadata              | 12 Mi UTF-16 code units for names, type declarations, IDs, relationship types and targets, base media type label up to 255 characters |
| Browser               | Worker deadline defaults to 60 seconds. The demo mounts up to 20 items and 5 connections per direction per page.                      |

These are implementation budgets. A larger valid package can exceed them. XML input supports UTF-8 and BOM-marked UTF-16 in both byte orders. If the XML declaration includes an encoding, it must agree with the bytes and name UTF-8 or UTF-16. The reader accepts [ZIP64 local sizes](../../packages/xlsx/fixtures/README.md#zip64-records-in-small-workbooks) and [single-disk version 1 directory records](../../packages/xlsx/fixtures/README.md#apache-commons-compress-samples) on small workbooks. Interleaved package streams, split archives, ZIP64 version 2 and extended end-record data are outside this profile. The inspector does not validate every ZIP field or extension. Original downloads preserve the entire source. A data-only copy builds a fresh package and can discard parts. The [edited-copy check](#verify-edited-copies-against-the-original-parts) requires a narrower UTF-8 profile and preserves the entries of accepted files.

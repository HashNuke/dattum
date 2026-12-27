# Inspect the SpreadsheetML schemas

The development inventory answers a narrow question. Given the same four [ECMA-376 fifth edition archives](https://ecma-international.org/publications-and-standards/standards/ecma-376/), which definitions, restrictions and references occur in their XML schemas? It does not open or validate a user workbook.

## Reproduce the report

Start at the repository root with dependencies installed. Save the original ZIPs from the links in [ecma.json](../../apps/playground/inventory/ecma.json) outside this checkout with their original file names. Keep the four volumes together. Part 3 contains compatibility rules in prose and has no XSD archive.

```sh
export DATTAM_XSD_DIR="$HOME/standards/ecma-376"
npm run inventory:xlsx -- "$DATTAM_XSD_DIR" --check
npm run --silent inventory:xlsx -- "$DATTAM_XSD_DIR" > "$DATTAM_XSD_DIR/report.json"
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

The report has three collections.

- `sources` identifies the volume, byte hash and independent counts.
- `schemas` contains files with a target namespace and structural nodes. Each node ID incorporates the volume digest, part, file, namespace and path. Sibling positions distinguish anonymous declarations and repeated local names. Follow `parent` to see enclosing choices and cardinality. A constraint on a child alone cannot describe every permitted occurrence.
- `references` links the declaring node to a target by expanded name and symbol category. `builtin` denotes the XML Schema namespace. `unresolved` means the target is outside the indexed declarations. The current report has 15,087 references including 14 unresolved XML and Dublin Core references. The command performs no network lookup.

For example, find the global `CT_Sheet` complex type in Part 4 `sml.xsd`. Its required `r:id` refers to an attribute named `id` in the relationships vocabulary. Following that reference yields the type `ST_RelationshipId`. Inspect the file's namespace before comparing that name to Part 1.

## Update an example

After changing the sample selection or presentation data, regenerate the summary and rerun the checks.

```sh
npm run inventory:xlsx -- "$DATTAM_XSD_DIR" --update
npm run inventory:xlsx -- "$DATTAM_XSD_DIR" --check
git diff -- apps/playground/src/schema-summary.json
```

For a new source revision retain the previous source identity and results separately. Recount each file independently. The `counts` digest covers the UTF-8 compact JSON array ordered by file name. Each row holds the file name and raw XSD counts of element, attribute, simpleType, complexType and enumeration nodes in that order. Include local declarations and references. Check the total of all XSD nodes independently too.

The totals include other Office vocabularies. Some requirements exist only in prose, including Part 3. Other editions, implementation differences, extensions, application behavior and worksheet fidelity need separate evidence. See [the fixture example](../usage/workbooks.md#compare-declarations) and [workbook release checks](release-checks.md#reproduce-the-workbook-exercises).

## Check an imported workbook

Rebuild the two synthetic inputs with `python3 packages/xlsx/fixtures/dialects.py`. The [fixture register](../../packages/xlsx/fixtures/README.md#dialect-pair) identifies their hashes, expected values, creator and separate verification steps. Use `npm test -- packages/xlsx` to check the original XML, relationship types, owner-relative resolution, matching dialects, cell values and negative cases.

Set `DATTAM_OUTPUT` to an existing scratch directory and run `npm run test:xlsx` with Chromium available. The browser test opens the Strict input, edits B1, attempts to open a contradictory workbook, verifies that undo still works, restores the edit and downloads the unchanged original and an explicitly converted data-only copy. It compares original bytes and reopens the converted file offline. The file retained as `strict-copy.xlsx` is the **Transitional** output of this exercise.

To verify these cases independently, inspect the raw XML before opening a file in a spreadsheet application.

1. Unzip the nested schema archives specified by the source pins into separate directories. Preserve each archive's relative file names for XSD imports. Use Part 2 for both dialects.
2. With a namespace-aware XML Schema validator, validate `[Content_Types].xml` against `opc-contentTypes.xsd`, and the two relationship parts against `opc-relationships.xsd`. Resolve the unique officeDocument target. Check that the relationship type and the workbook root namespace identify the same dialect.
3. Check each sample's workbook, worksheet, styles and shared strings directly against Part 1 `sml.xsd` for Strict and Part 4 `sml.xsd` for Transitional. Each workbook must fail against the other dialect. The data-only conversion includes just the workbook and worksheet in addition to the three package parts.
4. Check the original ZIPs separately with the Open XML SDK. Its reader may present normalized XML. Keep the raw namespace checks independent of SDK validation.
5. Open the converted file in Calc. B1 should be 14 and C1 should calculate 28. After changing B1 to 18, C1 should calculate 36. E1 is 0.125 with its percent style removed. Check A2 and B2 against the literal text in the source files. Repeat in Excel before claiming Excel results.

These steps describe the synthetic pair. Other packages can include many additional parts with their own schemas, relationship rules and extension processing.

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
- **Interaction.** Use the [catalog walkthrough](../usage/workbooks.md#inspect-file-contents). The workbook demo checks cancellation, same-name replacement and paged keyboard access. The main worksheet checks nested dialog focus and both narrow and wide layouts. Set `DATTAM_OUTPUT` to an existing scratch directory to retain `catalog-copy.xlsx` from the workbook demo.
- **Independent checks.** Compare the source with the fixture hash in `catalog.test.ts`. Check the manifest and relationship parts against the packaging schemas. Check all five XML parts of the copy, including the Transitional workbook and sheet, and confirm the absence of the external target. Open both artifacts in Calc with updates and macros disabled. Require no prompt and the expected recalculated values of 10 and 28. Record any Excel observations separately.

### Scope and resource limits

| Resource              | Current policy                                                                                                                        |
| --------------------- | ------------------------------------------------------------------------------------------------------------------------------------- |
| Compressed input      | 32 MiB                                                                                                                                |
| Expanded input        | 96 MiB per entry, 128 MiB total, maximum of 1 KiB or 500 times the compressed size per entry                                          |
| ZIP32                 | Up to 4,096 entries, name up to 1,024 bytes, central file header up to 65,535 bytes                                                   |
| Package relationships | 65,536 total, IDs up to 256 and types up to 2,048 UTF-16 code units                                                                   |
| Metadata              | 12 Mi UTF-16 code units for names, type declarations, IDs, relationship types and targets, base media type label up to 255 characters |
| Browser               | Worker deadline defaults to 60 seconds. The demo mounts up to 20 items and 5 connections per direction per page.                      |

These are implementation budgets. A larger valid package can exceed them. XML input supports UTF-8 and BOM-marked UTF-16 in both byte orders. If the XML declaration includes an encoding, it must agree with the bytes and name UTF-8 or UTF-16. Interleaved package streams, split archives and ZIP64 are outside this reader. The inspector does not validate every ZIP field or extension. Original downloads preserve the entire source. Edited copies rebuild a fresh package and can discard parts.

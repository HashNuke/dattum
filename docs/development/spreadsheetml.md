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

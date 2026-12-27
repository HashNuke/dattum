# Synthetic XLSX inputs

- `stock.xlsx` was hand-authored as OOXML and packaged with Python zipfile. Stock contains 茶 pot, numeric 0, Boolean false, a gap, literal =text and 007 in A1:F1. A3 is empty text and B3 an error. Orders has 5 in B2, B2*2 with a cached 10 in C2 and B2+1 without a cache in D2. Empty has no values.
- `calc.xlsx` was converted from the CSV line `id,cell` using LibreOffice Calc 26.2.7.3 on Linux. Its ZIP uses data descriptors.

Both files are independent of the Dattum writer. Expect typed values in tests and keep reference inputs unchanged across round trips.

- `typed-calc.xlsx` was created through LibreOffice Calc 26.2.7.3's UNO API using the Calc Office Open XML filter. The independent inputs are Items A1 text Café, C2 number 12 and D2 formula =C2*2, plus an empty sheet Spare. Expect 24 as the formula cache. SHA-256 is `a18f083ea1c2635a56939f8324697cb781ab2ce2570e8ed0947871b8d5315d71`.

- `edited-output.xlsx` is a saved Dattum output from the offline walkthrough. It is the artifact inspected independently in LibreOffice Calc, openpyxl and the Transitional schema checks. Do not use this output as the source of expected results. The usage guide and browser assertions describe the independent expectations.

- `formulas.xlsx` extends the hand-authored stock workbook with Orders E2 containing UNKNOWN(B2) and a cached #NAME? error, and F2 containing literal text =B2*2. Use it to verify offline source inspection and blocked data-only export. It has no desktop Excel verification.

- `calc-numbers.xlsx` was created independently through LibreOffice Calc 26.2.7.3 UNO, en-US. Sales A1:E1 contains 0.125, 1234.5, 45352, 0.5 and 45.25. Expected displays are 12.5%, $1,234.50, 2024-03-01, 12:00:00 and 45.25. SHA-256 `257e9187c9238b35904b673e4a91f6067f00fac67eeb8d108e2c143356b0c584`.

- `numbers-1900.xlsx` and `numbers-1904.xlsx` are Dattum outputs from **Formatting**. Both were opened independently in Calc and checked against the pinned Transitional schemas. See the [numeric display guide](../../../docs/usage/number-formats.md) for expectations and the serial 60 difference. SHA-256 digests in date system order are `56b85a4d1daeff1a08d01e7dd535dcb05712e6941f0a68c4c4551f12b6bd8b46` and `af083ae23d2a067cebdf6f6e8dc3d2a15771e68e1c6303232c2ce1cd7ac220ca`.

- `styles.xlsx` is the Dattum browser output from the styled blank and layout check. C6:D6 share an XF. A6:B7 is merged. A stores a nominal 220 CSS pixel width. SHA-256 `3cbfa75ae457753841990dccf7ecd16cce903e4533c118ffbde944de3c82e537`. This historical file predates the font order correction. The [Open XML SDK check](../../../docs/development/release-checks.md#check-xlsx-with-the-open-xml-sdk) rejects the third font. Keep its original bytes as a negative control.

- `calc-column.xlsx` was produced independently with LibreOffice Calc 26.2.7.3 through UNO. Sales column B has format `0.0%`. B1 contains Rate. A2, B2 and B3 hold 0.125. B3 has an explicit General override. Expect B2 to display 12.5%, A2 and B3 to display 0.125, B4 to contain text 007 and B5 through B1048576 to retain the percentage default. Calc also confirmed a missing cell style inherits the default while explicit `s="0"` restores General in this fixture. SHA-256 `5325577f6f3571c869f8c494d39a248f600acb38a79c4fb6f032378c562c9504`.

- `calc-sum.xlsx` was created through LibreOffice Calc 26.2.7.3 UNO, en-US, with no Dattum input. On Local sums, enter 2 and 3 in A1 and A2. Set A3 to `=SUM(A1:A2)`, B1 to `=SUM($A1:A$2)` and B2 to `=SUM(A2:A1)`. Recalculate and save as XLSX. All three are 5. Calc writes B2 with ascending endpoints. SHA-256 `88586d34e764e08161cb15dc1c22dc5f46f12f869b0b99ad1e6a3b138c4ad258`.

- `calc-row.xlsx` was produced independently with LibreOffice Calc 26.2.7.3 on Linux via UNO. Set column B to `0.0%`, row 2 to `0.00`, row 3 to `0.0%` and C3 to General. A2, B2, B3, C3, E3 and B4 each store 0.125. Expect 0.13 in B2 and 0.125 in C3. A new 0.125 at XFD3 displays 12.5%. SHA-256 is `df1e187024c19ec7f8e8877eb66119c91e13bb7706b53ca81e8f0894eddee26a`.

## Dialect pair

Run `python3 packages/xlsx/fixtures/dialects.py` from the checkout root to recreate the synthetic inputs. They use Python's standard library and fixed ZIP metadata. Keep application-saved copies separate.

| File                      | Expected vocabulary    | SHA-256                                                          |
| ------------------------- | ---------------------- | ---------------------------------------------------------------- |
| dialect-strict.xlsx       | Strict with via:id     | 0f1ff1766311d3cef0ef5f45f05be3371202ebcf4477605d64ef2957ac6f2cc7 |
| dialect-transitional.xlsx | Transitional with r:id | 3e945a4f2d6048503c9ab362d74480cb63aefef2177ebd3aed468b42c68ac021 |

Each Orders sheet contains Coffee in A1, 5 in B1, a B1*2 formula with cached 10 in C1, TRUE in D1 and 0.125 displayed as 12.50% in E1. A2 and B2 literally contain the Strict and Transitional SpreadsheetML namespace URLs, in that order. Converting the workbook must preserve both strings.

For each file the four SpreadsheetML parts passed their respective fifth edition ECMA-376 markup schemas. The two relationship parts and the type manifest passed the Part 2 schemas. The Open XML SDK 3.5.1 Microsoft365 validator reported zero errors. LibreOffice Calc 26.2.7.3 opened each without prompting and recalculated C1 to 28 after changing B1 to 14. Both the Calc Office Open XML and Calc MS Excel 2007 XML filters saved Transitional workbooks in this test. These are handmade fixtures. Application-produced Strict input and desktop Excel verification remain open.

## Local hyperlink example

`calc-catalog.xlsx` comes from LibreOffice Calc 26.2.7.3 via UNO on Linux, en-US. Create **Catalog** from an empty spreadsheet, insert a URL field in A1 displaying **View catalog** with the reserved test destination `https://example.invalid/fixture/catalog`, enter 5 in B1 and `=B1*2` in C1. Recalculate and save using **Calc Office Open XML**. Calc reopened the source without prompting, showing 10 in C1. The source passed Open XML SDK 3.5.1 validation for Microsoft 365. The source hash and the external relationship are checked in `catalog.test.ts`.

The expected import shows the label, 5 and a cached 10. Only the original keeps the link. A data-only copy after editing B1 to 14 should retain the label and formula, with a recalculated result of 28 in Calc. Never follow the link during verification.

## Local PivotTable inputs

- `calc-pivot.xlsx` is a LibreOffice Calc 26.2.7.3 workbook with a local DataPilot. Sales!A1:E5 contains the five fields and four orders listed in `pivot_strict.py`. Summary!A1:D5 groups Region by Product and sums Amount. D5 is 40.5. The original SHA-256 is `8cafe207d6e734c92994e7f3e09ec674f4f418bcf32b43d99c32b86ad6c46721`.
- `pivot-strict.xlsx` is a synthetic Strict input. Rebuild with `python3 packages/xlsx/fixtures/pivot_strict.py`. The script writes the workbook, cells and relationships independently, then takes just the report, cache definition and indexed records from the Calc fixture and changes their vocabulary. The worksheet IDs are 7 and 11. There is no named table. Verify the twelve parts with the matching schemas and SDK. Calc 26.2.7.3 opened the report, retained 40.5 after recalculation and refresh, then showed 58.5 after setting Sales!E2 to 27 and refreshing again. This tests Strict consumption. Calc saved the result as Transitional. SHA-256 `a8e6c8dbaec8538516f8c665faf8fa22c49e986e67cc7d8af5944ed4d1a30dd4`.

## Alternative values in Orders

Run `python3 packages/xlsx/fixtures/alternatives.py` after rebuilding the dialect pair. Both variants keep every file except sheet1.xml identical to its control. Use `npm test -- packages/xlsx/markup-samples.test.ts` to check the original alternatives, the selected values and the copy restriction.

| File                        | SHA-256                                                          |
| --------------------------- | ---------------------------------------------------------------- |
| alternate-strict.xlsx       | eda6870c5c903a697f0dfa10ebad39d6ce7d3efc67517eeca14a89947b665be3 |
| alternate-transitional.xlsx | 54d2e4461bb75462b533d7e3d72035daa98d900ab89debbef14deddb34e808d4 |

B1 offers 91 for a synthetic future namespace, 5 for the sheet vocabulary and a fallback of 37. C1 offers 98 for the future namespace and a fallback formula `=B1*2` with a stored result of 10. Dattum understands the matching sheet vocabulary in this part. It selects 5 and reads the formula and its stored result. This matches the hand-authored dialect pair exactly. A reader selecting 37 can recalculate the same formula as 74. That difference is intentional in the inputs. See [the independent checks](../../../docs/development/release-checks.md#compare-alternate-cell-values) before interpreting a successful schema validation.

## Office metadata in a data-only copy

Run `python3 packages/xlsx/fixtures/office_metadata.py` after rebuilding the Orders dialect pair. Both variants are synthetic. Each adds an optional path, revision fields, calculation engine information, worksheet and view identifiers, row metrics, a font flag and two default style names. The markup follows the observed extension shapes described in [MS-XLSX](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/), including the two different vocabularies used by the path choice and its leaf. The Strict variant tests the same inputs against a different host vocabulary. Neither file was created with desktop Excel.

| Source                     | SHA-256                                                          |
| -------------------------- | ---------------------------------------------------------------- |
| metadata-strict.xlsx       | 95b6f5dba4e270ba884fc154c57213f2fde308aba3a960724fb1a5984f8c2914 |
| metadata-transitional.xlsx | 5c2528159a1aa66569d2c76ee73a40a64905090b7848a1a5e942da0dcfd36800 |

The independent controls have Orders A1 = Coffee, B1 = 5, C1 = `B1*2` with saved result 10 and E1 = 0.125. LibreOffice Calc 26.2.7.3 reopened both new files and recalculated 10. The Open XML SDK 3.5.1 validator reported zero errors for the Microsoft 365 target. The SDK selected B1 = 5 and C1 = `B1*2` with cache 10 when processing all parts for Office 2007 and Microsoft 365.

## Workbook written by the Open XML SDK

[sdk-orders.xlsx](sdk-orders.xlsx) was generated independently with the [Orders program](sdk_orders.cs), .NET 10 and DocumentFormat.OpenXml 3.5.1. The source SHA-256 is `4e7e92050f90815acbdc891a0eb96eae768915dceeb2e6072634eff00ba519b3`. Rebuild in a temporary directory from the repository root with the .NET SDK installed.

```sh
dir=$(mktemp -d)
dotnet new console -o "$dir/Orders"
dotnet add "$dir/Orders" package DocumentFormat.OpenXml --version 3.5.1
cp packages/xlsx/fixtures/sdk_orders.cs "$dir/Orders/Program.cs"
dotnet run --project "$dir/Orders" -- "$dir/sdk-orders.xlsx"
```

The SDK generates a fresh root relationship ID and ZIP timestamps. Compare uncompressed entries after normalizing only that ID. The SDK uses the workbook media type as the default XML content type, absolute package targets, an inline Coffee label and prefixed cell tags. Orders B1 is 5, C1 is `=B1*2` with saved result 10, D1 is true and E1 is 0.125 with number format 10. The program writes the Boolean as `1` per MS-OI29500 §2.1.660. The SDK constructor taking a Boolean produced `true` in a separate trial. That representation is outside this reader profile.

After editing B1 to 8, check for C1 equal to 16 on initial open and E1 displayed as 12.50% under an English locale. Check the original formula and absence of a stale value in the output XML separately.

## ZIP64 records in small workbooks

Run `python3 packages/xlsx/fixtures/zip64/python_samples.py` with Python 3.14.4 to repack the Strict Orders fixture. The input XML and the seven part names stay identical. Only the worksheet uses extended local sizes. The ordinary central directory records the final sizes.

- `zip64/python-seek.xlsx` stores both actual sizes in the local extension.
- `zip64/python-stream.xlsx` starts with zeros in that extension. A descriptor after the worksheet data gives the CRC and both 64-bit sizes.

Check the part names and each uncompressed byte against `dialect-strict.xlsx` independently of the Dattum writer. Compression and ZIP metadata can vary by producer version. Both files displayed Coffee, 5, 10 and 12.50% in A1, B1, C1 and E1 on opening in LibreOffice Calc 26.2.7.3. The Open XML SDK 3.5.1 reported zero errors on both examples with markup compatibility processing off and on.

### Apache Commons Compress samples

`zip64/ArchiveControls.java` repacks the seven Transitional Orders parts. The six controls use OpenJDK 21, Apache Commons Compress 1.27.1, Commons IO 2.16.1, Commons Lang 3.16.0 and Commons Codec 1.17.1. With those JARs on `CLASSPATH`, run this command from the repository root.

```sh
TZ=UTC java --class-path "$CLASSPATH" packages/xlsx/fixtures/zip64/ArchiveControls.java
```

| Mode                    | Seekable file                            | Stream                                                |
| ----------------------- | ---------------------------------------- | ----------------------------------------------------- |
| AsNeeded                | Ordinary sizes, reserved local extension | Ordinary sizes, 32-bit descriptor                     |
| AlwaysWithCompatibility | Both sizes in extended fields            | Both sizes in extended fields, 64-bit descriptor      |
| Always                  | Extended sizes and central offsets       | Extended sizes and central offsets, 64-bit descriptor |

Both Always modes include a single-disk ZIP64 version 1 end record, its locator and an ordinary end record with matching fields. Always includes a redundant zero disk number in the central extension. The AsNeeded controls use ordinary ZIP32 end records. In each mode the uncompressed part contents must match `dialect-transitional.xlsx`. Compare entry values and the actual uncompressed bytes separately from compressed lengths.

All six passed Open XML SDK 3.5.1 validation with markup compatibility processing off and on. Calc 26.2.7.3 showed 10 in C1 on open and after recalculation. These tests cover packaging. The independent ZIP producers reused the synthetic XML in the repository.

## Shared product labels

Rebuild the dialect pair first, then run `python3 packages/xlsx/fixtures/shared_labels.py`. The two synthetic workbooks share a six-reference, four-item table. Orders uses Coffee, Coffee and Tea. Catalog uses Cocoa, Water and Coffee. Its Water entry uses an XML character reference. This makes changes in spelling observable when an entry moves. Neither file contains private data.

| Input                    | SHA-256                                                          |
| ------------------------ | ---------------------------------------------------------------- |
| labels-strict.xlsx       | 1e4456cb673a4aa3d65c45fcee036d5963869909ab8764901bb41d1d88ab779a |
| labels-transitional.xlsx | e63dee67e54a80fe207c2c5709f8bd3b2b17b3e05227b5ea29205c29a47bcbc4 |

Both eight-part controls passed the applicable ECMA-376 markup and package schema checks and Open XML SDK 3.5.1 validation. LibreOffice Calc 26.2.7.3 read the six labels above and the five saved results. Orders C1 through C3 were 10, 16 and 12. Catalog C1 and D1 were 6 and 8. The same results appeared after full recalculation. These are source observations. Desktop Excel verification is pending.

## Opening worksheet

Run `python3 packages/xlsx/fixtures/opening_tabs.py` after rebuilding the product labels above. Both derived files list Orders (sheet ID 74) before Catalog (19). The workbook relationships list Catalog first. The opening tab is position 1, Catalog, and the leftmost tab is position 0, Orders. Only Catalog has a selected tab flag. The order and values of the six labels are unchanged.

For an independent producer, use LibreOffice Calc 26.2.7.3. Name the first sheet Orders and set A1 to Coffee. Add Catalog, put Cocoa in its A1, select Catalog and save using the Calc Office Open XML filter. The checked-in result came from UNO with `setActiveSheet` and `storeAsURL`. Verify the stored index, both labels and the selected sheet after reopening. Timestamps can vary on regeneration.

| Input                     | SHA-256                                                          |
| ------------------------- | ---------------------------------------------------------------- |
| opening-calc.xlsx         | 7a5e092060707f3a5af5fd45726a7e1d6e0e54cb64cc0083a3887c75ebd01c75 |
| opening-strict.xlsx       | f247554a2195a058a34a8828ae1f5767bebc4daa14d413de3901de34734f7e35 |
| opening-transitional.xlsx | 1669927ca43d9efaac6b8260905b01d3bd14bc465f8b213a001ef3bf91271a37 |

Calc opened all three files on Catalog. Open XML SDK 3.5.1 accepted all three in both validation modes. All eight parts in each synthetic workbook passed the applicable schemas. The Calc workbook, worksheets and styles passed the raw Transitional schema. Calc wrote `xml:space` on shared text, which the raw schema rejected. Keep this producer case separate from the schema-positive pair.

## Hidden worksheet controls

Run `python3 packages/xlsx/fixtures/hidden_tabs.py` from the repository root to reproduce four synthetic files without invoking the product reader or writer. In each workbook, the fourth worksheet is selected, the first visible one is Orders and the relationships start with Catalog. The workbook order governs the saved index. The **hidden-links** pair tests calculation across worksheet boundaries. The **hidden** pair has only local arithmetic.

| Worksheet |  ID | State              | A1         |  B2 | C2 local      | C2 with links           |
| --------- | --: | ------------------ | ---------- | --: | ------------- | ----------------------- |
| Rates     |  61 | hidden             | Duty       |   3 | B2*2 gives 6  | Orders!B2*2 gives 10    |
| Orders    |   7 | visible by default | Coffee     |   5 | B2*2 gives 10 | Internal!B2+B2 gives 12 |
| Internal  |  99 | veryHidden         | Adjustment |   7 | B2*2 gives 14 | B2*2 gives 14           |
| Catalog   |  13 | visible explicitly | Cocoa      |  11 | B2*2 gives 22 | Rates!C2+B2 gives 21    |

Each synthetic file passed the eight part schemas and Open XML SDK 3.5.1 validation. Calc 26.2.7.3 opened on Catalog and recalculated all four C2 values. With links, changing Orders B2 to 8 yielded 16, 15, 14 and 27. Saving again in Calc changed Internal to ordinary hidden in all four files. Verify the XML directly when checking the two states.

The independent **hidden-calc.xlsx** was created in LibreOffice Calc 26.2.7.3. Add Rates, Orders and Catalog in order. Use the same A1 and B2 values and local formulas from the table. Hide Rates, select Catalog and save as Office Open XML. The SDK accepted this file. The raw Transitional schema accepted the workbook, worksheets and styles. Its shared-string xml:space attribute failed the raw schema.

| Input                          | SHA-256                                                          |
| ------------------------------ | ---------------------------------------------------------------- |
| hidden-calc.xlsx               | b9f0def78908f4a75fa34326666a66b3f4da5fa1ff13a6c412d60db42a35643b |
| hidden-links-strict.xlsx       | b8cd554c03d4e41437fb7d5c55983bc155b6fb655da022defc0a51cc247facff |
| hidden-links-transitional.xlsx | 87263cbb8ba140cb607f4e6371ad5a3492672727f734e6da2878efe28e03fe6b |
| hidden-strict.xlsx             | 1864e66a305781b39bb8dd1cd8f8b047220c6440a0b026be851aad7e6efc9b59 |
| hidden-transitional.xlsx       | c5752d56e475a2c78f4b92deb053387423693243191b60ba5565d621a1da023f |

### Saved worksheet ranges

Run `python3 packages/xlsx/fixtures/dimensions.py` after rebuilding the two opening-tab inputs. These are deliberately inconsistent examples. Catalog declares A1 and contains Cocoa at A1, a formatted blank at B3 and Water at F9. Orders correctly declares A1:E3. The second tab opens first. Its ID is 19.

Both files passed the applicable schemas and Open XML SDK checks. Those checks do not prove that the declared range contains all cells. LibreOffice Calc 26.2.7.3 loaded Water and saved the range as A1:F9 in both files. This is separate from checking the original declaration.

| Input                        | SHA-256                                                          |
| ---------------------------- | ---------------------------------------------------------------- |
| dimensions-strict.xlsx       | fe962d28bbc28c4e3ddb565a29ec932cf8bc15e4e82ef8e92a055c2868e0aa2c |
| dimensions-transitional.xlsx | 4a214f82c6d693745c82cc21f9c40bb1b60676ceae1378db93a476fac4efdb1c |

### Exact worksheet ranges

The same `dimensions.py` command builds two additional inputs for reviewed edits. Only the Catalog worksheet differs from the stale samples. Its saved range is A1:F9, and B3 holds 0.125 using the existing percentage style. Every cell record now represents a stored value or a formula. To isolate one stale declaration, change A1:F9 to A1:F8 while leaving B3 populated.

Both original inputs passed the applicable schemas and both Open XML SDK policies. LibreOffice Calc 26.2.7.3 opened on Catalog with Water in F9 and 12.50% in B3. Orders C1:C3 showed 10, 16 and 12 before and after recalculation. Calc retained A1:E3 and A1:F9 on resave.

| Input                          | SHA-256                                                          |
| ------------------------------ | ---------------------------------------------------------------- |
| exact-ranges-strict.xlsx       | 44e165e12227f0aa0a8a64bdebad9bc92cd73de40c1761976e8b2ec419f6ad7c |
| exact-ranges-transitional.xlsx | d73d1863ed632ffac9b7a97b0d6631cf0848a6c41ea76c954b26a06a4230fdaf |

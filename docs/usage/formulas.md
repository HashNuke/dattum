# Calculate local worksheet formulas

Open **Formulas** and choose **Set C2 to 4**. E2 changes from 9 to 18
and the E6 total becomes 49.5. **Introduce cycle** makes E2 read the total
that includes it. Check the cycle error and undo. **Copy F2 down** changes
the relative row and preserves the fixed axes. The new F3 source is
`=$C3*D$2`. Enter a formula beginning with an equals sign in the formula
input. Use the grid's value input for literal edits.

## Attach a calculation observer

```js
import { createCalculation, copyFormula } from "@dattam/core";

const results = createCalculation(editor);
const e2 = { sheetId: "sales", row: 1, column: 4 };
const revision = editor.getWorkbook().revision;
editor.applyFormulas(revision, [{ ...e2, formula: "C2*D2" }]);
const amount = results.read(e2);
const work = results.stats();
const copied = copyFormula("$C2*D$2", { row: 1, column: 0 });
results.dispose();
```

Source in the API excludes the leading equals sign. Pass an explicit
`formula: undefined` to clear a formula. Formula writes share the revision,
validators, history and change stream with scalar changes. Regular writes
cannot replace formulas. Calculations leave imported caches and workbook
revisions alone. Attach a presenter formatter to display computed values,
as the playground does. The XLSX view keeps the original cache visible.

## Scope and limits

The local subset includes A1 references, mixed anchors, sheet qualifiers,
arithmetic, comparison, concatenation, SUM, lazy IF and single-cell
INDIRECT with A1 text. SUM ignores text and booleans in referenced ranges.
Direct arithmetic accepts decimal numeric text, booleans and blanks as
numbers. An active cycle produces #CYCLE!. Error results are objects with
an error field. Unsupported imported functions produce #NAME?. The parser
limits input to 8,192 UTF-16 code units and 2,048 tokens. Calculation limits
syntax depth to 128 and each formula to a million evaluation steps including
populated range entries. A limit failure produces #LIMIT!.

The observer evaluates synchronously on the calling thread. Changes to
one input can affect every result. Run **Calculation benchmark** for
independent, chained and fan-out fixtures in a separate worker. Reports
include initial calculation, edit time and number of evaluations. For
large workloads consider owning the entire editor in a worker.

The synthetic Sales arithmetic, SUM and mixed copy examples above were
checked independently with LibreOffice Calc 26.2.7.3. Desktop Excel
comparison remains pending. Parsing or evaluating a formula locally does
not extend the XLSX export subset.

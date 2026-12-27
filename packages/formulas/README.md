# @dattum/formulas

Parse spreadsheet expressions, calculate sparse sheets and find dependencies without an editor, browser or server. This ESM package has no runtime dependencies.

```sh
npm install @dattum/formulas
```

## Calculate a total

Coordinates are zero-based. Store a formula in a `formula` property without the leading equals sign. A string such as `"=A1"` stays literal.

```js
import { createFormulaEngine, createFormulaSheet } from "@dattum/formulas";

const sales = createFormulaSheet({
  id: "s",
  name: "Sales",
  cells: [
    { row: 0, column: 0, value: 4 },
    { row: 1, column: 0, value: 5 },
    { row: 0, column: 1, value: { formula: "SUM(A:A)" } },
  ],
});
const engine = createFormulaEngine({ revision: 0, sheets: [sales] });
try {
  const total = engine.read({ sheetId: "s", row: 0, column: 1 });
  const result = engine.dependencies().dependents({
    sheetId: "s",
    area: "A2",
    revision: 0,
    limit: 10,
  });
  console.log(total, result.matches[0].owner); // 9 and the coordinates of B1
} finally {
  engine.dispose();
}
```

Use `createFormulaReader` with the same input when you only need `read`
and `dispose`. Bundlers can then leave out the inspector. Both entry points
compute from formula source and ignore imported cached results.

### Bring a live data source

A `FormulaSource` supplies `getSnapshot()` and `subscribe(notify)`. The engine
expects synchronous, trusted access to the whole model. A policy passed to
`dependencies()` governs inspection only. Keep the engine itself on the trusted
side of any access boundary.

- Return the same immutable snapshot until a commit. Publish the next snapshot with a higher safe integer revision before notifying. Preserve sheet IDs and use distinct names ignoring case. Undo also advances the revision.
- Emit `{ revision, changes }` with every affected coordinate, including cleared cells. An empty array means no retained cells changed. Omit `changes` to force a scan. For structural edits, apply any source rewrites in the host before publishing the snapshot. Core handles rewrites for its own workbook transactions.
- Each `FormulaSheet` must provide consistent `read`, `cells` and `range` results. Yield only populated positions, once each in row-major order. Range endpoints are inclusive. Supply a sparse iterator for large inputs. The in-memory factory consumes its input once and builds this index for you.
- Use `externalDependencies: true` on snapshots when other features, such as conditional formatting, can read cells outside the index. Check each query’s `incomplete` flag before using it as an exhaustive list.
- By default one subscription drives calculation and watches. A host that coalesces nested edits can register each watch in its own notification phase with `subscribeAfterCommit`. Both subscription methods return cleanup functions. Keep host reads free of callbacks into the engine. A failed read causes a fresh scan on the next access.

## Supported expressions

The evaluator supports arithmetic, comparisons, concatenation, SUM, IF and single-cell INDIRECT. Use `parseFormula` to check a source expression and inspect static references. An unsupported function can parse with `problem: "unsupported"`. This release does not calculate VLOOKUP or XLOOKUP.

`copyFormula("$A1+B$2", { row: 1, column: 1 })` returns `"$A2+C$2"`. Use `highlightFormula({ draft: "=A1+1", formulaDraft: true })` for draft highlighting, including the equals sign. Offsets in parsed expressions exclude that sign.

## License

Apache-2.0. Copyright 2026 Akash Manohar John. See LICENSE and NOTICE.

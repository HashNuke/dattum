# Calculate local worksheet formulas

Open **Calculate a sales total** and choose **Set C2 to 4**. E2 changes from 9 to 18
and the E6 total becomes 49.5. **Introduce cycle** makes E2 read the total
that includes it. Check the cycle error and undo. **Copy F2 down** changes
the relative row and preserves the fixed axes. The new F3 source is
`=$C3*D$2`. Enter a formula beginning with an equals sign in the formula
input. Use the grid's value input for literal edits.

## Preview a formula without saving it

In **Calculate a sales total**, choose **Reset formulas**. With E2 selected,
enter `=C2*D2+3` and click **Preview formula**. The preview shows 12 and
lists C2 and D2. E2 still holds 9. Try `=1+` for an error, then correct the
expression and choose **Save formula** to change the sheet.

The preview runs on a detached copy of this small sales sheet. For a live
workbook, `createCalculation(editor)` from `@dattum/core` reuses the workbook’s
sparse storage and listens for committed changes. Existing imports of
`parseFormula`, `highlightFormula` and `copyFormula` from core continue to work.

## Calculate without the editor

Install `@dattum/formulas` alone to use it from Node or a browser. Coordinates
are zero-based. Only objects with a `formula` property contain expressions.
Omit the leading equals sign in storage. Text like `"=1+2"` stays literal.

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

## Preserve text in a formula

1. Open **Spreadsheet** with the starter sales data. Type `=+B2` in A12. The cell displays **Tea**. Double-click A12 or select it and read the formula bar to see the expression.
2. Select B2 and choose **Formulas → Trace Dependents**. A12 appears in the list. Close the trace and change B2. A12 follows the edit.
3. Enter `=0^0` in B12. The result is `#NUM!`. Select B12, replace its expression in the formula bar with `=0^-2` and press Enter. The result changes to `#DIV/0!`. Undo to restore the previous expression and error.

Prefix `+` retains a scalar's type. For example, `=+"02"` returns the text `02`. A further arithmetic operation such as `=+"02"+1` converts that text to a number and returns 3. A blank is interpreted by the enclosing operation. A top-level blank reference gives 0. Existing errors propagate through the prefix.

When upgrading, check any custom formatters that expect a numeric result from prefix `+`. The calculation observer now returns the original text or Boolean. To request numeric conversion use a numeric operation. A zero base and zero exponent give a numeric error. A negative exponent with a zero base gives a division error. These two power outcomes follow the observed Excel behavior. LibreOffice Calc 26.2.7.3 produced 1 and a numeric error respectively in an independent check.

These examples exercise local calculation. XLSX export currently accepts only [a restricted set of formula sources](workbooks.md#compatibility-evidence). The prefix and power examples are outside that set.

## Attach a calculation observer

```js
import { createCalculation, copyFormula } from "@dattum/core";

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
one input can affect every result. Run **Developer details → Calculation benchmark** for
independent, chained and fan-out fixtures in a separate worker.
Choose **Unary plus chain** to carry the text `02` through 50,000 or
100,000 formulas and verify the type at the last cell. Reports
include initial calculation, edit time and number of evaluations. For
large workloads consider owning the entire editor in a worker.

The synthetic Sales arithmetic, SUM and mixed copy examples above were
checked independently with LibreOffice Calc 26.2.7.3. Desktop Excel
comparison remains pending. Parsing or evaluating a formula locally does
not extend the XLSX export subset.

## Find dependents

In **Calculate a sales total → Dependencies**, select B5. D2 has two direct occurrences
and D3 and D4 each have one range occurrence. Choose **Column B** or
**B2:B10** to change the query. Include downstream results to see E1
through D2. **Observe B5** changes the address read by A2 through
INDIRECT. **Unresolved target** demonstrates incomplete coverage.

```js
// Insert before results.dispose() in the “Attach a calculation observer” example.
const inspector = results.dependencies();
const request = {
  sheetId: "sales",
  area: "B5",
  revision: results.stats().revision,
  match: "intersects",
  downstream: true,
  limit: 100,
};
const page = inspector.dependents(request);
const inputs = inspector.precedents(e2, request.revision);
const stop = inspector.watchDependents(
  { sheetId: "sales", area: "B:B", limit: 100 },
  ({ added, removed }) => renderChanges(added, removed),
);
```

Call the returned cleanup to stop watching. Watches follow fixed addresses
and compare the first page at the latest committed revision. Nested writes
can coalesce. A query cursor is single-use, local to the inspector and valid
for the original request, revision and permission version. Up to 16 cursors
are retained. Pass it as `cursor` on the next request. Read through the last
page for cycle status. Pages contain up to 1,000 matches. Traversal stops
at 64 levels, 100,000 expanded owners or 500,000 candidate visits and marks
coverage incomplete.

Use `exact` for identical geometry, `contained` for references wholly inside
the query, or `intersects` for overlaps. A direct match has a one-cell path.
A downstream match shows one witness path. Static spans are offsets in the
owner's source. Runtime targets have no text to rewrite. The current INDIRECT
subset follows observed reads and the address expression. It does not force
full volatile recalculation on every edit.

For restricted clients pass `{ version, allow }` to `results.dependencies`.
The host must authorize the entire inclusive zero-based rectangle
`{ sheetId, top, bottom, left, right }`. Authorizing an owner permits its
reference tokens to be returned. Bump the numeric policy version and
resubscribe whenever access changes. Restricted results conservatively
report incomplete coverage. Keep the editor and unrestricted inspector
private. Use **Dependency lookup** in the benchmark to compare index build,
first page, full enumeration and a changed runtime edge.

## Insert rows or columns and retarget references

Open **Calculate a sales total → Reference edits**. Preview insertion before row 5.
The owner D8 moves to D9 while the range on Summary expands. Commit,
undo and redo. Reset before trying column B or retargeting. Use **Change
A1** between preview and commit to see a stale proposal rejected.

```js
const preview = editor.previewReferences({
  kind: "insert",
  revision: editor.getChangeRevision(),
  sheetId: "sales",
  axis: "row",
  before: 4,
});
if (await hostApproves(preview.formulas))
  editor.commitReferences(preview.token);
else editor.cancelReferences(preview.token);
```

Set `count` to a positive integer to insert several adjacent rows or columns
in the same transaction. The default is one. Both `before` and the resulting
coordinates must fit the worksheet. The review counts moved cells and lists
formula changes, including changes to owners on other worksheets. In the
example, adding `count: 2` shifts D8 to D10.

Insertion moves stored cells and adjusts references to shifted coordinates
even with dollar signs. A whole column stays compact. Unsupported formulas,
out-of-bounds moves and unresolved sheet references block insertion. Supply
a ReferencePolicy with unsupportedMetadata set if the host has additional
structures it cannot move. An editor holds one public preview. The
[worksheet menu](worksheet-menus.md#insert-rows-and-columns) reviews its
own request independently. A change to the workbook makes earlier revisions
stale. An insertion into unused space that changes only the selection leaves
a pending public preview valid. Inserting immediately after a referenced
range leaves that range unchanged.

An insertion refuses to move or change a formula with an imported result.
It also refuses a split merge or a target sheet with a table or conditional
rules. A cell policy cannot authorize a change to stored layout or format
regions. The operation has a limit of 500,000 unique writes, counting
vacated positions as well as destinations. An individual large operation
can use the entire undo budget. Undo it before making another edit if you
need to restore the prior sheet.

For a targeted correction use a fresh dependency page. The host chooses
exact single-cell occurrences to review. Here the owner is D2.

```js
const revision = editor.getChangeRevision();
const page = inspector.dependents({
  sheetId: "sales",
  area: "B5",
  match: "exact",
  revision,
  limit: 100,
});
const ids = page.matches
  .filter(
    ({ owner, kind }) =>
      kind === "static" &&
      owner.sheetId === "sales" &&
      owner.row === 1 &&
      owner.column === 3,
  )
  .map(({ id }) => id);
const correction = editor.previewReferences(
  {
    kind: "retarget",
    revision,
    ids,
    from: { sheetId: "sales", row: 4, column: 1 },
    to: { sheetId: "sales", row: 4, column: 2 },
  },
  policy,
);
```

Use the same approval and cancellation steps as insertion. The host must
authorize the full formula text and affected coordinates. Set synchronous
`policy.allow(cell, action)` for reads and writes and increment
`policy.version()` when rights change. The excluded count covers readable
unselected static overlaps. Dynamic targets, literal strings, partial range
overlaps and downstream consumers are never retargeted automatically.

Insertion, its undo and its redo advance `editor.getStructureRevision()`.
Rebind integrations based on coordinates, including scoped agent tables,
after rechecking row and column permissions. Dirty markers compare stored
content at fixed coordinates. For large operations use **Row insertion**
in the worker benchmark. Structural edits in the editor itself are synchronous.

## Review a deletion

`reviewDeletion` uses the full rows or columns of the current selection on
a trusted authored worksheet. Each presenter can hold one pending decision.
The editor’s public insertion and retarget preview is independent. A real
change to the workbook invalidates both kinds of review.

```ts
import { reviewDeletion } from "@dattum/core";

const review = reviewDeletion(presenter, "row");
try {
  if (review.summary.changed) {
    const accepted = await askUser(review.summary);
    review.commit(accepted);
  }
} finally {
  review.cancel();
}
```

The summary includes up to 20 examples of lost, moved or rewritten
formulas. Counts may overlap. A moved owner can also have a new formula.
`brokenFormulas` counts surviving formulas that acquire at least one new
`#REF!` token. `brokenReferences` counts the occurrences. If row 2 is
deleted, `SUM(A1:A3)` becomes `SUM(A1:A2)`, `SUM(A1:A2)` becomes
`SUM(A1:A1)`, and `$A$2+1` becomes `#REF!+1`. A full-column
`SUM(A:A)` keeps its text and can return a different total. Quoted
addresses used by INDIRECT remain unchanged. The current XLSX writer
refuses formula sources with error literals.

A partial merge, table or conditional rules on the target worksheet,
unresolved or unsupported formula, denied coordinate, or unsafe cache
blocks deletion. A reference policy cannot grant permission to move
formatting or layout. Verification of cached formulas follows static
inputs transitively and refuses uncertain dynamic paths. It stops at a
separate limit of 500,000 visits to formula owners, references, index nodes
and candidate cells.

Review and commit each validate up to 500,000 unique writes. They run
synchronously. Accepting a change clears redo. A large change can evict
earlier history, and the review warns conservatively using the current
combined undo and redo size. One undo restores the values, source and
geometry together, subject to current permissions. Rebind integrations
when the structure revision changes.

## Show live results in a trusted worksheet

Pass a calculation factory when creating the presenter for a workbook you
authored. The grid and default copy use the calculated result with the
cell's number format. Raw copy uses the calculated scalar. Formula source
copy still requires a host policy. The value bar shows source for a selected
formula. Live display alone leaves formula cells read-only.

```ts
import { createCalculation, createWorkbookPresenter } from "@dattum/core";

const presenter = createWorkbookPresenter(editor, {
  calculate: createCalculation,
});
// Pass presenter to WorksheetGrid or mountWorksheet.
// After unmount, release both the presenter and its calculation.
presenter.dispose();
```

Omit the factory for imported workbooks. Imported caches do not become
verified by displaying them. The optional snapshot reader is tied to its
workbook revision and throws when used after a change or disposal.

## Enter formulas in a worksheet

In the **Spreadsheet** playground, double-click **Sales E2** or press
**F2**. The cell and the value bar both show `=C2*D2`. Press Escape, change
C2 to `4` and press Enter. E2 now shows **$18.00**. Undo the edit to get
**$9.00** again.

Choose **File → New blank workbook** and enter `2` in A1, `3` in A2 and
`=SUM(A1:A2)` in A3. Press Enter to see **5**. Change A2 to `4` to see
**6**. A formula with invalid syntax stays in the editor. Correct it or
press Escape. A valid expression with a circular reference shows
`#CYCLE!` until you correct the reference or undo the change.

- Type `=` yourself to begin a formula. You can paste the remaining
  expression after it. Use `'=1+2` for text that starts with an equals sign.
- Pasting a complete `=1+2` into an empty editor or over the entire value
  stores text. Grid paste always previews scalars. A pasted batch cannot
  overwrite an existing formula.
- Replace a formula directly by typing a number or text. To clear it,
  edit the source, remove all its characters and press Enter.
- Editing text has its own native undo. After committing, use worksheet
  undo to restore the previous value, source and dependencies together.

### Enable direct formula entry

For a trusted new workbook, opt in when creating the editor. Both
`mountWorksheet` and `WorksheetGrid` use the same presenter.

```ts
import {
  createAuthoredWorkbook,
  createWorkbook,
  createWorkbookPresenter,
} from "@dattum/core";

const { editor, entry } = createAuthoredWorkbook({
  source: "new",
  workbook: createWorkbook([{ id: "s", name: "Sales" }]),
  formulas: true,
});
const presenter = createWorkbookPresenter(editor, { entry });
presenter.draft("=1+2", "formula");
if (!presenter.commit()) console.warn(presenter.getSnapshot().error);
// Unmount the view before releasing the presenter and its calculation.
presenter.dispose();
```

The presenter owns the calculation. Omit the separate `calculate` option.
A custom renderer can use `presenter.createFormulaInput?.()` for each
text field, forwarding the selection start before an input, then the new
text, caret, input type and directly typed character. Release the adapter
with its field. For programmatic entry, `presenter.draft("=1+2")` stores
literal text. Only pass the second argument `"formula"` for intentional
source. The lower-level `entry.applyFormula(revision, at, "1+2")` takes
source without the leading equals sign.

The change feed uses `formula-entry` when direct entry sets, replaces or
clears a formula. Cached formulas, errors and table-owned formulas remain
protected. Keep the capability local to this workbook. Imported workbooks,
collaboration replicas and agent transactions retain their own policies.
The local calculation grammar is broader than the [XLSX writer](./workbooks.md).

## Highlight formula syntax

In the spreadsheet, click **Sales → G2**. The formula bar shows
`=E2+E2*F2`. Both occurrences of E2 have the same color. Double-click G2
or press F2 to see the same colors in the cell. Select E10 to see a
function and range in `=SUM(E2:E9)`.

Enable [direct formula entry](#enable-direct-formula-entry) on a new,
trusted workbook first. Import the optional stylesheet after the base
styles. The following example uses the live presenter before disposal.

```ts
import { bindFormulaHighlights, mountWorksheet } from "@dattum/dom";
import "@dattum/dom/style.css";
import "@dattum/dom/formula.css";

const unmount = mountWorksheet(host, {
  presenter,
  rows: 40,
  columns: 12,
  highlight: bindFormulaHighlights,
});
// Call unmount() before presenter.dispose().
```

With the same CSS imports and `bindFormulaHighlights`, use the React prop.

```tsx
<WorksheetGrid
  presenter={presenter}
  rows={40}
  columns={12}
  highlight={bindFormulaHighlights}
/>
```

Both editors keep a native textarea. An inert layer renders the colors.
During text composition and in forced-color mode the browser draws the
text. Pasted literal text stays plain. Colors indicate the structure of
a draft, including partially typed formulas. Check the result of Enter
for validation errors.

For a custom renderer, call `highlightFormula(presenter.getSnapshot(), sheetName)`
from `@dattum/core`. Slice the original draft with each span's `start`
and exclusive `end` in UTF-16 units. Offsets include the leading equals
sign. The six reference colors repeat in order of appearance. Case,
dollar signs and reversed range endpoints share the same color.
Use the active sheet name to match qualified and local references.
An empty array means render the original text as-is. This includes
literal input and drafts over 8,192 source units or 2,048 tokens.

## Expand the formula bar

In the [spreadsheet playground](/spreadsheet/), select G2. Use the chevron
at the right edge to expand the formula bar. Tab from the field to the
button and press Space or Enter to change its size with the keyboard.
Double-click a cell or press F2 to keep editing in the grid.

In a text cell, press Ctrl+Enter or Cmd+Enter to insert a line break.
The collapsed field scrolls horizontally and shows a count when the
value has multiple lines. Expand it to wrap long lines and see more of
the draft. Enter applies the edit. Escape cancels it. Changing the height
does neither. A read-only formula can also be expanded for inspection.

Use `bindFormulaBar` to opt in on a mounted worksheet. Import the base
stylesheet and `@dattum/dom/formula.css` as shown above. Install the
binding after any syntax highlighting so the line indicator sits outside
the highlighted field.

```ts
import { bindFormulaBar } from "@dattum/dom";

const field = host.querySelector<HTMLTextAreaElement>(
  ".dattum-value-bar textarea",
)!;
const bar = bindFormulaBar(field);
const unsubscribe = presenter.subscribe(bar.refresh);

// Run during cleanup, before unmounting the worksheet.
unsubscribe();
bar.dispose();
```

The binding keeps the original textarea, selection and native input events.
It listens for input and leaves command handling to the host. Call
`bar.refresh()` after changing the value programmatically. If your view
renders asynchronously, call it after the new value reaches the field.
Dispose the binding once per mount to restore the previous attributes.

## Add a total or inspect formulas

In the starter Sales sheet, select empty C10. Choose **AutoSum** on
Home or in **Formulas**. You should see 20 and the value bar should show
`=SUM(C2:C9)`. Change C2 to 4 to see the total rise to 22. Choose
**Show Formulas** to display the source in the grid. Choose it again
to return to the results. Copying while inspecting still uses the
formatted result, and your undo history stays intact.

For a new sheet, enter 2 and 3 in A1 and A2. Select both cells and choose
**AutoSum**. The total goes in A3. A horizontal selection places the total
immediately to its right. A selection of one empty cell checks the adjacent
numbers above and to its left. If both directions contain numbers, select
the ones you want to add.

On a fresh Sales sheet, try **AutoSum** on C2. A warning above the sheet
tabs identifies the occupied cell. Dismiss it or move to C10 and try
again. A warning leaves your data and undo history intact. If a validator
rejects the edit, the same area shows an error.

AutoSum accepts up to 10,000 consecutive numbers, including live formula
results. It requires a blank output outside a table and an unmerged range.
It checks up to 10,000 upstream coordinates for a circular reference.
If it cannot verify the inputs, the sheet stays unchanged. Select a smaller
list or inspect the formulas. An explicit selection containing blanks or
text needs a correction. For free-form ranges, edit the formula directly.

Use the same group in a plain JavaScript or React embed with the
formula-enabled presenter above.

```ts
import { formulaTools, homeRibbon, worksheetMenus } from "@dattum/core";

const { group, commands } = formulaTools();
const menus = {
  ribbon: [...homeRibbon, group],
  bar: [...worksheetMenus.bar, group],
  commands,
};
```

When calling `autoSum` through the menu model, handle a rejected command.
Selection guidance carries a read-only `severity` property set to
`"warning"` on the error. Other failures propagate unchanged. Check the
property when routing the message to your own UI and use the message as
display text.

The command IDs are `autoSum` and `showFormulas`. Commands require a live
formula-enabled presenter. The latter is a per-view toggle, available as
`presenter.getSnapshot().showFormulas`. Both the normal grid and ordered
worksheet projection honor it.

## Trace formulas on the current worksheet

Open **Spreadsheet**, select **Sales → C2**, and choose **Formulas → Trace
Dependents**. E2 uses C2 directly. Check **Include downstream formulas**
to follow the amount through G2, E10 and G10. Click an address to jump
to it. Choose **Precedents** on E10 and click the range to select E2:E9.
The pane follows the current selection. It moves below the grid on a phone.

To change one occurrence, select **Sales → E2** and trace its dependents.
G2 contains `=E2+E2*F2`. Check the **second** E2 in G2, enter **E3** in
**New reference**, then choose **Review changes**. The proposed formula is
`=E2+E3*F2`. Compare the original with the proposal. Cancel to keep
working on the address or choose **Apply changes** to publish one edit.
Undo restores the original formula and calculated results.

Each direct static occurrence is listed separately. Downstream results
show one path per owner. Character positions start
at one and include the equals sign. Whole columns and range overlaps are
searchable. A runtime observation from `INDIRECT` shows where the last
evaluation read data. Unresolved expressions can make results incomplete.
Only direct, unqualified single-cell matches on the same sheet can be
checked for replacement. Partial ranges, qualified addresses, runtime
targets, cached formulas, table-owned formulas and downstream paths stay
read-only. Dollar anchors survive the change.

### Embed a trace controller

Use the [authored presenter](#enable-direct-formula-entry) before disposal.
The same controller works without React or a browser.

```ts
import { createFormulaTrace } from "@dattum/core";

const trace = createFormulaTrace(presenter, { limit: 25 });
try {
  const page = trace.read("dependents", true);
  for (const match of page.matches) {
    console.log(match.label, match.token, match.via);
  }
  const chosen = page.matches.find((m) => m.editable);
  if (chosen && trace.preview) {
    const change = trace.preview(page, [chosen], "E3");
    // Show change.formulas and change.excluded before asking for approval.
    if (await hostApproves(change.formulas)) change.apply();
    else change.cancel();
  }
} finally {
  trace.dispose();
}
```

Pass the original frozen matches and page. `trace.next(page)` consumes a
page when `page.more` is true. The default limit is 50, with a maximum
of 1,000. A fresh query, new selection, draft, history change or disposal
invalidates a pending review. Each editor holds one reference review
across all views. Catch stale-review errors and ask for fresh approval.
`excluded` counts unselected direct static overlaps. The calculation
and workbook remain owned by the host and presenter.

### Trace through hidden worksheets

A visible result can depend on a hidden worksheet. The calculation still follows that path. A trace can reach the visible result and shows **Hidden worksheet** in place of each hidden step. Use `match.label` and `match.via` for display. The raw dependency coordinates and workbook remain available to trusted code.

Check `page.more` even if `page.matches` is empty. A page can consist entirely of references whose destinations are hidden. The optional `page.hiddenMatches` counts omitted matches across the pages read so far. Treat it as a lower bound while `more` or `incomplete` is true. In a workbook with hidden sheets, replacement requires a complete query with no hidden targets. If the last page confirms there are no hidden or unresolved matches, choose **First matches** or call `trace.first(page)` to revisit earlier results for replacement. This consumes the current page and retains the completed check only for that same query and selection. A new read starts its own check.

For a narrower query, supply the existing `DependencyAccess` via
`{ access, limit }`. It must authorize each complete rectangle and
the reference text of every permitted owner. The scoped inspector has
no preview method and stays on the active sheet when jumping.
Keep the workbook and presenter in trusted code. An inspector policy
only governs the results and actions of that inspector.

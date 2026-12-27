# Measuring the editor core

Run the relevant benchmarks together once at the end of each numbered milestone. During implementation, use focused tests and small deterministic fixtures to check behavior. Choose the scenarios below that exercise the work delivered in the milestone.

From a clean checkout run `npm ci`, then use the benchmark CLI. It builds the core once and writes an array of versioned JSON reports, one per editor mode. Use `--out` to save a report outside the worktree.

```sh
npm run bench -- --suite core --rows 200 --seed 42
npm run bench -- --rows 50000 --out ../representative.json
npm run bench -- --rows 100000 --out ../stress.json
npm run bench -- --mode table --scenario table.sort --samples 5 --warmups 1
```

Choose `spreadsheet`, `table` or `both` (default). The four scenarios are `core.create`, `core.edit`, `core.navigate` and `table.sort`. The last requires a table. Rows must be 101–100000 and the seed an unsigned 32-bit integer. The default 200-row fixture uses five warmups and 30 measured samples. Larger fixtures default to one warmup and three measured samples.

Durations in milliseconds cover a complete batch. Creation times one fresh editor, editing writes twice, navigation moves 100 times, and sorting includes a subsequent edit by ID. Edit and navigation cases repeat with 0, 1 and 20 listeners. Each sample starts fresh. Data generation, non-creation setup and all correctness checks run outside the timed interval. The 120000 ms per-case deadline includes setup and verification. Override with `--timeout-ms`. Synchronous commands finish before timeout or cancellation can take effect.

Check status, input digest, result digest, scenario versions, seed, sample sizes and environment before comparing runs. Keep the two modes separate. The median covers measured batches. A null p95 indicates fewer than 30 samples. Heap delta is unavailable. Failed checks and timeouts make the CLI exit nonzero. These are headless timings. They exclude rendering and interaction latency.

In the playground choose **Benchmarks**, configure a mode and scenario, and select **Run benchmark**. Cancel between batches or download the JSON after completion. The panel runs core methods on the browser main thread. Large presets show the matching CLI command and skip browser execution. Use the production build when comparing output with the CLI.

## Routine browser checks and milestone runs

For a PR, build once with `npm run build` and run the relevant production walkthroughs with Chromium. These exercise editing, navigation, correctness and downloads. They skip large fixtures and timing loops. Use a Playwright Chromium installation or set `DATTUM_CHROMIUM` to an executable.

```sh
node --import tsx apps/playground/check-grid.ts
node --import tsx apps/playground/check-formulas.ts
```

At milestone close, choose the relevant measurements in one command. With no names, `npm run bench:examples` runs all seven examples. The runner validates the list before building, builds once, then runs the examples in the requested order. A failure stops the run and identifies any remaining examples.

```sh
npm run bench:examples -- --help
DATTUM_OUTPUT=../reports npm run bench:examples -- grid formulas pivots
```

| Example         | Extra checks with measurements enabled                                                                   |
| --------------- | -------------------------------------------------------------------------------------------------------- |
| `grid`          | Load, resize and scroll through both large Stock sheets                                                  |
| `agents`        | Cancel a scan, then group and edit Sales rows                                                            |
| `formulas`      | Calculate chains and fan-out, inspect dependencies, trace and restore references, insert and delete rows |
| `filters`       | Filter, copy, edit and restore rows                                                                      |
| `formatting`    | Apply one or 32 styles, clear, merge, navigate sheets and addresses, and inspect changes                 |
| `pivots`        | Refresh pivots, update tables and verify file exports and refusals                                       |
| `collaboration` | Replay 500 accepted edits with duplicates and a conflicting edit                                         |

Most examples use both 50,000 and 100,000 rows. File workloads have their own limits below. After a production build, `node --import tsx apps/playground/check-grid.ts --measure` runs just that example without rebuilding. Use `DATTUM_URL` only with the grid to target a running playground instead of the local preview. Compare results from the same build and environment.

The group command saves a log of each walkthrough’s standard output in `DATTUM_OUTPUT` alongside any files that walkthrough saves. Use a fresh directory per run. The separate core, browser, file and formula compatibility commands below keep their own reports.

## Comparing presentation paths

Install Chromium once with `npx playwright install chromium` or set `DATTUM_CHROMIUM` to an existing executable. The runner builds the production playground, starts a loopback preview, operates the same controls as a user, verifies the JSON download and closes both browser and server.

```sh
npm run bench:browser -- --out ../smoke.json
npm run bench:browser -- --preset standard --rows 200 --path all --out ../presentation.json
```

Choose `core`, `presenter`, `dom`, `react` or `all`. Smoke takes one sample. Standard discards five warmups and keeps 30 samples per path. Each starts a new 200-row table with seed 42. The bounded fixture keeps this comparison reproducible while the views render all 1,600 cells. Treat the results separately from large core benchmarks.

Open **Benchmarks → Presentation** and choose **Run comparison**. Each path selects a record, sets its quantity to 502 and sorts by label. The presenter and rendered views also try a draft of 999 and cancel it. Verify the same digest across columns, then change **Action** to inspect another stage. Keep the tab visible and leave focus on the grid. Press Escape or choose **Cancel** to stop. Partial reports include sample counts. The CLI exits nonzero on incomplete or incorrect results.

JSON reports use `presentation.replay` version 1. Setup, mount and disposal are separate durations. For each action, dispatch return, model publication, presenter emission, first DOM mutation observer callback and next animation frame are elapsed milliseconds from the same start. Adding them would double count work. The frame callback approximates presentation and can precede paint. Input value changes may produce no observable mutation. A null means unavailable or inapplicable. Zero can reflect clock resolution. Listener checks count live subscriptions and callbacks after a real cleanup write. The browser does not expose a total DOM listener count.

## Local XLSX round trip

For the external formula case inventory and suite exclusions, see [Check the external Excel reference set](compatibility-tests.md).

Use the same Chromium setup as the presentation benchmark. Run one fresh browser per size.

```sh
npm run bench:xlsx -- --rows 50000 --out ../xlsx-50k.json
npm run bench:xlsx -- --rows 100000 --out ../xlsx-100k.json
npm run bench:xlsx -- --rows 50000 --dialect strict --out ../strict-50k.json
npm run bench:xlsx -- --rows 100000 --dialect strict --out ../strict-100k.json
```

The input is identical for both targets. The optional `--dialect` selects `transitional` (default) or `strict` for the data-only copy. Each run records `outputDialect` and checks that the reopened copy has the requested vocabulary. Compare default output with older reports first. Compare different targets separately.

The deterministic Stock worksheet spans 52 columns. A, B, C and AZ hold text, a row number, a Boolean and three times the row number. Orders adds three populated cells. The script opens the file offline, jumps to the last AZ value, applies -7, scrolls to the top left, returns to the edited cell, downloads a data-only copy and reopens it. At both large presets it cancels another export and another import and checks the previous edit.

The worker decode and reply delivery fields are components of the time to the first interactive grid. Delivery includes structured cloning and scheduling. First grid measures file selection through the first grid layout effect, before paint. Edit measures Apply to the first animation frame with the expected new value. Scroll measures a diagonal jump to the first frame with the expected top-left cell. Export measures the worker request through receipt of new bytes. Peak process memory is unavailable. Each report is a single observation. Compare with prior milestone reports under matching conditions. A single observation is insufficient to establish a regression.

### Compare ZIP32 and ZIP64 input

Use the optional `--archive` flag for matched inputs. Keep the row count, browser, output dialect and row annotations the same within each pair.

```sh
npm run bench:xlsx -- --rows 50000 --archive zip32 --out ../zip32-50k.json
npm run bench:xlsx -- --rows 50000 --archive zip64 --out ../zip64-50k.json
npm run bench:xlsx -- --rows 100000 --archive zip32 --out ../zip32-100k.json
npm run bench:xlsx -- --rows 100000 --archive zip64 --out ../zip64-100k.json
```

The two inputs contain the same compressed parts in the same order. The ZIP64 control adds 116 bytes for the Stock worksheet’s extended sizes and the single-disk directory records. This isolates packaging overhead on ordinary workbooks. It does not measure multi-gigabyte inputs.

Both variants open **Inspect file** after the timed edit and scroll, require a complete relationship index, verify the expected storage label and compare **Download original** with the input byte for byte. `inputArchive` identifies the requested layout. `inspectMs` measures expansion, hashing and indexing in a separate worker. `inspectDeliveryMs` includes the response transfer and scheduling. Omit `--archive` to skip this worker and keep the original benchmark sequence. Compare the export measurements with runs that used the same sequence.

### Measure an edited copy that keeps workbook parts

In **Benchmarks → Large sheets**, expand **Measure edited XLSX copies**. Choose the row count and either numbers or formulas with saved results. Run the file benchmark and download the JSON report. Production builds load the diagnostic worker when you open this section. After the readiness message you can run offline. Development builds need Vite. Use a small fixture for the **Cancel file benchmark** recovery check.

```sh
npm run --silent bench:preserve -- --rows 200 --kind formulas --cancel-check
npm run --silent bench:preserve -- --rows 50000 --kind values --out /tmp/values.json
npm run --silent bench:preserve -- --rows 50000 --kind formulas --out /tmp/formulas.json
npm run --silent bench:preserve -- --rows 100000 --kind formulas --out /tmp/stress.json
```

With `--cancel-check`, the first attempt uses the requested row count and formulas. The 200-row check cancels as soon as the control appears. Larger runs cancel during first-row verification. After cancellation the walkthrough starts a fresh job with your chosen size and result type.

Each production run builds a Transitional workbook from the small Orders fixture with four populated cells per row across 52 columns. A contains shared text, B the row number, C a Boolean and AZ either a number or a local formula with a stored result. Two independent edits set B1 and the last populated B cell to −7. Each edit starts from the original. The check compares all seven uncompressed parts with independently generated expectations. A formula run must remove one saved result per row.

- `setupMs` and `openMs` cover sample generation and the initial import. `editMs` measures applying the value to the workbook.
- `prepareMs` covers the public call, including a fresh worker, input transfer, reading, comparison, rewrite, compression, verification and reply. The inner stage timings omit some overhead. `checkMs` measures the separate byte comparison afterwards.
- `retainedArchiveBytes` counts the original plus one output buffer. Workbook objects and worker allocations are excluded. Peak memory is unavailable. Each report includes environment and revision information.

Use prior results from the same machine and compare the two cell positions separately. Use 50,000 rows as the normal target and 100,000 as a stress case. Keep the 60-second default worker deadline for both. Time to prepare a copy and time to redraw the edited cell measure different operations.

### Compatibility checks on large worksheets

For the paired workload, keep the same data and declare an optional vocabulary on Stock. Each row has one extra attribute from that vocabulary.

```sh
npm run bench:xlsx -- --rows 50000 --row-hints --out ../hints-50k.json
npm run bench:xlsx -- --rows 100000 --row-hints --out ../hints-100k.json
```

Compare `decodeMs` and `firstGridMs` against previous reports for the same size and workload. The `xlsx.compatibility` case verifies the skipped attribute count under **Source workbook → Compatibility details**, the distant edit, scrolling, import cancellation at large sizes and a byte-for-byte download of the original. The extra attributes block an edited copy, so this workload omits export timing and rejects `--dialect`. For a small interactive example, choose **Open compatibility sample** in the **Open an XLSX file** demo (`/demos/workbooks/`) and expand the same details.

The `xlsx.office-layout` case uses the same cells with an Office descent metric on each row. This metric contributes to row layout. Dattum skips it, reports that loss and allows a confirmed data-only copy. The check verifies the original bytes, exports the selected dialect and reopens the distant edit. Use **Open metadata sample** for the small interactive example.

```sh
npm run bench:xlsx -- --rows 50000 --office-row-heights --out ../office-50k.json
npm run bench:xlsx -- --rows 100000 --office-row-heights --out ../office-100k.json
```

Choose one annotation flag per run. Use the same dialect on both revisions when comparing export time. If an earlier release blocked the download, compare only the shared stages through the edit and scroll.

## Large worksheet replays

In Benchmarks → Large sheets, choose **200 · manual only** and **Load sheet**
to practice jumping to AZ199 and back to A1. This size disables timing and
does not produce a report.

For a comparable measurement, load a fresh 50,000-row sample. Go to AZ49999,
edit the number, scroll both axes back to A1 and return to check your edit.
Toggle Inspector to change the available width. Run benchmark replaces the
manual sample. Cancel or press Escape between synchronous steps. Use
Download JSON to keep a report. A cancelled or failed run has no valid timing
comparison.

```sh
# Use the prior milestone’s matching report as before.json
npm run bench:browser -- --scenario view.scroll --rows 50000 --inspector on --preset standard --out after.json
npm run bench:compare -- before.json after.json
```

Keep separate reports for 100000 rows and for `--inspector off`. The standard
preset runs five warmups then 30 samples. Smoke takes one sample. Both time a
single fresh editor allocation through the first grid animation callback.
The stock-wide-v1 fixture populates A, B, C and AZ. Generating the fixture and
decoding XLSX are outside this measurement. No isolated peak memory reading
is available in this setup, so peakMemoryBytes is null.

Each repetition starts at A1, jumps to AZ on the penultimate row, alternates
negative numbers, scrolls diagonally to the origin and returns. Edit timings
start at Apply, after draft entry. Dispatch measures click completion,
publication observes the editor subscription, mutation observes the selected
cell and editFrame ends at the next animation callback. These intervals
overlap. A callback measures a rendering opportunity, not physical paint.
Scroll measures time until A1 reappears after setting both scroll offsets.
The run checks selection, raw and displayed values, focus and the mounted
cell limit including overscan. Inspector nodes are counted separately.

Compare reports accepts two local core report arrays or two view.scroll v1
reports up to 2 MiB each. It recomputes median and p95 from raw durations.
Positive median changes warrant investigation. Zero baselines omit percentages.
The CLI exits unsuccessfully on invalid input, workload mismatches and failed
correctness checks. Keep viewport, device scale, runtime, operating system,
locale, fixture, inspector, preset and execution source matched. Review
hardware and lockfile warnings before drawing conclusions. Presentation and
XLSX reports use different protocols and are rejected.

## Trace and replace references

In **Calculate a sales total → Developer details**, choose the **Trace and
replace** workload. Select 50,000 rows, then 100,000 rows. Run and
download each report. The browser worker uses one value per row and
the same 10,000 independent formula owners at both sizes. The 200-row
smoke test uses 200 formulas.

The first query builds a dependency index after calculation. The worker
then times 100 point queries and reports the nearest-rank p95. It checks
a 25-match column page and measures the time to review changing B1 from
`=A1*2` to `=A2*2`, commit, query the refreshed graph and undo.
The result must go from 2 to 4 and back to 2. Compare the same browser,
hardware and workload. Review and apply currently rescan stored cells
to check exact source and count excluded occurrences. Page timing
measures the index query separately.

## Sort lists and calculate table columns

Under **Developer details**, use **Filter inventory → Measure a worksheet list** or **Summarize sales with a pivot table → Measure a worksheet table**. Use 50,000 rows for the usual workload and 100,000 as a stress case. Each click creates an isolated worker and a fresh workbook. Download the JSON before the next run. Compare the same scenario, row count and browser environment across builds. These are individual timings in milliseconds and exclude rendering.

- `worksheet.list` sorts a reverse numeric rank, combines two filters, copies a 25-by-3 block, edits a visible record so it drops out, undoes the edit and writes outside the range. The checks verify physical source identity, clipboard text, result counts and disposal.
- `worksheet.table` reviews a range, creates a named table with a same-row multiplication in each record, reads all calculated values and checks their total, undoes and redoes creation, edits one operand, then checks append. The history count measures retained cells. Heap usage is unmeasured. Creation includes calculation. The 100k case verifies refusal at the table limit. Compare successful appends only with other successful appends. A batch that fills 100k formulas uses the full cell history budget. The benchmark checks undo immediately.
- `xlsx.table` runs when you select **Transitional XLSX** or **Strict XLSX** under **Measure a worksheet table**. It builds Orders with three columns, changes the final quantity and writes a formatted package. The report times preparation, writing, package inspection, import and verification separately. It checks the dialect, linked table, retained column rule and source restrictions. The last amount must equal 12 and the total must equal 300,006 at 50k or 600,006 at 100k. Compare runs with matching dialects. The cancel control remains available while a job is running.
- `worksheet.pivot` uses **Measure a worksheet pivot** in the same pivot demo. The five-column source has 32 regions, two products, a formula per order and 1,024 separate numeric formats outside the data. The worker checks the source size, grand total, first page, Tea total, last source edit, stale refusal, refreshed total and a jump through the last page. Setup includes creating the worksheet and calculation. Binding reads all rows. Grouping uses that snapshot. Refresh reads the new revision and aggregates it with the same filter. The freshness time covers 10,000 checks together. Page times exclude DOM updates. The reference count totals contributing IDs across cells, both margins and the overall total. Heap bytes are unavailable in this worker.

- `xlsx.pivot` uses **Measure a worksheet pivot → Transitional XLSX** or **Strict XLSX**. Choose 10,000 rows to reach 50,000 data cells. Editing the final quantity makes the last Amount 12. The worker writes and reopens the report, verifies its 32 groups and 60,006 total and checks the incoming links for the table, report, definition and indexed records against the observed relationships. The workbook and report must reference the same definition.
- `xlsx.pivot-limit` uses 50,000 or 100,000 rows in those file modes. They contain 250,000 and 500,000 source cells. A successful check reports setup and refusal times with no file size or write time. Keep these separate from completed exports. Choose **In memory** to run pivot analysis at either row count.

At milestone close, include `filters` and `pivots` in the [browser measurements](#routine-browser-checks-and-milestone-runs) for these scenarios.

### Compare name box navigation

Open **Format percentages → Developer details → Measure name box navigation**.
Run the 50,000-row baseline and the 100,000-row stress case. Download each
`worksheet.addresses` report. The worker first warms both paths, then alternates
which runs first across six pairs. Each sample has 200 jumps, 100 sheet
switches and 50 reversed selections. It includes the last possible address.
A missing publication, changed selection direction or document edit fails the run.

Compare `directMs` for pre-resolved targets with `boxMs` for typing the same
addresses programmatically and submitting them. These are medians for the
entire sequence. Inspect `direct` and `box` for the six raw times in each mode.
Both use the same presenter, sample and observers. Setup, assertion time and
DOM work are excluded. Use a separate browser walkthrough for focus and
scrolling. Sub-millisecond samples can be close to the browser clock resolution.

### Clear and restore a worksheet column

Open **Format percentages → Developer details → Measure a worksheet clear**.
Choose 50,000 or 100,000 rows. Download the JSON for a repeatable comparison
with the same browser, revision and row count. The first run loads a worker.

`worksheet.clear` fills column A with consecutive integers and merges B and C
on 256 rows. It clears the last whole row and undoes it, then clears the
whole of A in one step. The worker checks the empty sheet bounds and every
value after undo. Setup, the two clears, column undo and verification are
timed separately. These times cover worksheet commands and calculation.
They exclude rendering, worker startup and download.

### Insert two rows and recalculate

In the formulas demo open **Developer details**, choose **Insert two rows and
recalculate**, then run the calculation and download the JSON. Compare
`worksheet.insert` at 50,000 and 100,000 rows on the same browser.

The worker inserts two rows before row 2 inside a SUM, shifting the formula
itself and updating a second sheet's reference to it. Preview, commit, undo,
redo and editing the new A2 each have a separate time in milliseconds. Commit
and edit include synchronous recalculation. The worker checks that one undo
restores the original source and total, then checks that entering 7 after redo
increases the second sheet's total by 7. Fixture creation, initial calculation,
correctness checks, rendering and download are outside those timings.

### Delete two rows and recalculate

In the same panel, choose **Delete two rows and recalculate**. Both
two-row workloads use a formula-enabled presenter and the same starting
document. Runs of the earlier insertion workload used a standalone
calculation observer. Use the same version for direct comparisons.

`worksheet.delete` removes rows 2 and 3. The second sheet’s total drops
by 5. The benchmark checks the restored original after undo, redoes the
change, then edits the new A2 from 4 to 11. The smaller total increases
by 7. The JSON reports `previewMs` for the synchronous review and
`commitMs` for accepting, revalidating and calculating. Time spent in the
confirmation dialog and browser rendering are outside this worker sample.

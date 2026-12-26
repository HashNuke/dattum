# Measuring the editor core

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

In the playground choose **Benchmarks**, configure a mode and scenario, and select **Run benchmark**. Cancel between batches, rerun with the same seed or download the JSON. The panel runs core methods on the browser main thread. Large presets show the matching CLI command and skip browser execution. Use the production build when comparing output with the CLI.

## Comparing presentation paths

Install Chromium once with `npx playwright install chromium` or set `DATTAM_CHROMIUM` to an existing executable. The runner builds the production playground, starts a loopback preview, operates the same controls as a user, verifies the JSON download and closes both browser and server.

```sh
npm run bench:browser -- --out ../smoke.json
npm run bench:browser -- --preset standard --rows 200 --path all --out ../presentation.json
```

Choose `core`, `presenter`, `dom`, `react` or `all`. Smoke takes one sample. Standard discards five warmups and keeps 30 samples per path. Each starts a new 200-row table with seed 42. The bounded fixture keeps this comparison reproducible while the views render all 1,600 cells. Treat the results separately from large core benchmarks.

Open **Benchmarks → Presentation** and choose **Run comparison**. Each path selects a record, sets its quantity to 502 and sorts by label. The presenter and rendered views also try a draft of 999 and cancel it. Verify the same digest across columns, then change **Action** to inspect another stage. Keep the tab visible and leave focus on the grid. Press Escape or choose **Cancel** to stop. Partial reports include sample counts. The CLI exits nonzero on incomplete or incorrect results.

JSON reports use `presentation.replay` version 1. Setup, mount and disposal are separate durations. For each action, dispatch return, model publication, presenter emission, first DOM mutation observer callback and next animation frame are elapsed milliseconds from the same start. Adding them would double count work. The frame callback approximates presentation and can precede paint. Input value changes may produce no observable mutation. A null means unavailable or inapplicable. Zero can reflect clock resolution. Listener checks count live subscriptions and callbacks after a real cleanup write. The browser does not expose a total DOM listener count.

## Local XLSX round trip

Use the same Chromium setup as the presentation benchmark. Run one fresh browser per size.

```sh
npm run bench:xlsx -- --rows 50000 --out ../xlsx-50k.json
npm run bench:xlsx -- --rows 100000 --out ../xlsx-100k.json
```

The deterministic Stock worksheet spans 52 columns. A, B, C and AZ hold text, a row number, a Boolean and three times the row number. Orders adds three populated cells. The script opens the file offline, jumps to the last AZ value, applies -7, scrolls to the top left, returns to the edited cell, downloads a data-only copy and reopens it. At both large presets it cancels another export and another import and checks the previous edit.

The worker decode and reply delivery fields are components of the time to the first interactive grid. Delivery includes structured cloning and scheduling. First grid measures file selection through the first grid layout effect, before paint. Edit measures Apply to the first animation frame with the expected new value. Scroll measures a diagonal jump to the first frame with the expected top-left cell. Export measures the worker request through receipt of new bytes. Peak process memory is unavailable. Each report is a single observation. Run repeated trials under matching conditions before drawing regression conclusions.

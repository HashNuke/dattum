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

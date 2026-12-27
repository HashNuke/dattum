# Dattum

Dattum is an embeddable spreadsheet editor package. Think TinyMCE or Lexical
for spreadsheets.

Support both ways of using Dattum:

- Give developers a Lexical-style extensible architecture so they can compose
  their own spreadsheet editor and add custom behavior.
- Provide prebuilt configurations or packages so developers can embed a
  spreadsheet with ready-to-use editing tools.

## Project notes

Use `~/notes/dattum/` for shared project notes, regardless of the checkout
directory name. Follow `~/notes/AGENTS.md` for labnotes. For example, run
`~/notes/bin/create-labnotes dattum "benchmark editor baseline"` and record
checkpoints and verification in the generated file.

Reserve `docs/usage/` and `docs/development/` for future usage and contributor
guides. Keep the current API reference, designs, proposals and research in
`~/notes/dattum/docs/`. Keep implementation briefs and progress checklists
in `~/notes/dattum/milestones/`. Its `index.md` owns implementation order.
Use unnumbered milestone filenames and titles. Follow `~/notes/AGENTS.md`
when maintaining those records.

## Development

- Follow test-driven development (TDD). Add a focused test, run it and
  verify the expected failure before implementing the behavior. Make it
  pass, refactor with tests green, then run the full suite before marking
  a milestone complete.
- Document public TypeScript APIs with TSDoc, including important defaults,
  errors, usage examples and cleanup. Explain non-obvious invariants near the
  code. Run `npm run docs:api` to validate and generate the reference.
- Plan each milestone in checkpoints. Request Claude Opus design review
  before implementation. If its usage is exhausted, use Codex Astra xhigh.
  Request Astra xhigh review before each small commit. Merge GitHub pull
  requests with merge commits to preserve history.

Implement editor behavior in TypeScript first, including formula dependencies,
queries, and browser XLSX integration. Rust, WebAssembly, and a native backend
are optional later experiments. Keep the playground runnable with npm alone.

Plan each incremental milestone as a runnable vertical slice. Demonstrate the
new behavior end to end in the playground. Each milestone and sub-slice,
including benchmarks and headless APIs, needs interactive controls, visible
results and a reproducible browser walkthrough. See the playground
requirement in `~/notes/dattum/milestones/index.md`.

## Performance

Run one benchmark pass at the end of each numbered milestone. Use focused
correctness tests at checkpoints and on individual PRs. Record the matched
workloads, environment and results with the milestone. Keep the default
browser walkthroughs small. Use `npm run bench:examples -- <names>` to
include the relevant large examples in that pass. See the [benchmark
guide](docs/development/benchmarks.md#routine-browser-checks-and-milestone-runs).

Aim for responsive editing, navigation, and scrolling with around 50k rows.
Use 100k rows as a stress test where some slowdown is reasonable. Compare
like-for-like workloads and watch for regressions. For larger datasets,
consider what work belongs on the server.

## Working in this repo

- For planned work, start with `~/notes/dattum/milestones/index.md` and the
  linked designs. Check `~/notes/dattum/docs/public-api.md`, the README,
  source and tests for current behavior.
- Keep parsing, calculation and dependency inspection in `packages/formulas`.
  This package must work without the editor, framework or DOM. Keep workbook
  storage and revision policy in `packages/core`, browser interactions in
  `packages/dom`, and React bindings in `packages/react`. Exercise public
  entry points in `apps/playground`. Preserve plain JavaScript embedding.
- Prefer open-source Lucide icons for controls. Import only the icons used,
  keep accessible labels and retain the license notices in shipped builds.
- Keep presentation decisions and draft state in a browser-free presenter as
  the UI evolves. Views render snapshots and forward actions. Keep document
  rules in core so the same behavior is available headlessly.
- Reproduce the behavior with a small deterministic fixture. Cover core
  semantics in `packages/core/editor.test.ts` and cross-package behavior in
  `apps/playground/src/workspaces.test.tsx` or focused adjacent tests.
- From the repo root, use `npm ci` for a clean install, `npm run dev` for the
  playground, and `npm test -- <file>` for focused checks. Before handoff run
  `npm test`, `npm run typecheck`, `npm run lint`, `npm run format:check`, and
  `npm run build` as relevant. Report unverified checks and the demo steps.
- For Excel work, follow `~/notes/dattum/docs/excel-compatibility.md`.
  Use synthetic fixtures. Keep reference results independent of Dattum's output.
- For changes affecting formula dependencies or reference-bearing features,
  use the review checklist in `~/notes/dattum/docs/formula-dependencies.md`.
  Apply it to structural edits and data imports as well as formula code.

## Changelogs and releases

Keep a separate `CHANGELOG.md` in each public package. The root
`CHANGELOG.md` links to those histories. For every new feature, add a
bullet under `## Unreleased` in `### Added` in each affected package.
Use `### Changed`, `### Fixed` or `### Removed` for other user-visible
changes. Create headings only when needed. Explain what callers can do,
what changed for existing hosts and how to migrate. When refining an
unreleased feature, revise its bullet so readers get one accurate entry.

Stage the entries with the code, tests, docs and relevant changeset. Review
`git diff --cached -- 'packages/*/CHANGELOG.md'` and include the entries in
the same commit as the change. Use Changesets to plan versions. Keep the
package histories hand-written to avoid duplicate generated entries.

Release all public packages together at the same version. Before publishing,
verify every package version and exact internal dependency, then replace
`## Unreleased` in each history with `## X.Y.Z - YYYY-MM-DD` using the
release date. For a package with no direct changes, briefly record the
dependency update or version alignment. Commit the histories and versions
together in the release PR. Start a new Unreleased section with the first
user-facing change after release. Publish only verified archives from the
merged, tested main branch with explicit authorization.

## Pull requests

Write each PR as a short changelog. Group concrete changes under Added,
Changed or Fixed, omitting empty sections. Lead with what users can observe.
Include a numbered walkthrough with expected results, API or migration notes
when relevant, checks actually run and any known limits. Link to the demo or
usage guide when available. Keep each bullet focused on one change.

## Spreadsheet integration

Every user-facing worksheet feature belongs in the main playground at
`/spreadsheet/`. Wire it to the active document through public capabilities
and demonstrate it on the starter data. Keep File → New blank workbook
usable as well. Focused examples can teach the same action. Keep incompatible
host models and developer diagnostics clearly separate. Cover the integrated
workflow, including errors and recovery, in a browser test.

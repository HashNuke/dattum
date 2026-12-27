import {
  createNameBox,
  createWorkbook,
  createWorkbookEditor,
  createWorkbookPresenter,
  selectionAddress,
  type WorksheetDestination,
} from "@dattam/core";

type Range = Extract<WorksheetDestination, { kind: "range" }>;
type Step = Range & { text: string; label: string };

function itinerary(rows: number) {
  const steps: Step[] = [];
  for (let i = 0; i < 50; i++) {
    const row = rows - i - 1;
    const here = { row, column: 0 },
      edge = { row: 1048575, column: 16383 };
    steps.push(
      {
        kind: "range",
        sheetId: "sales",
        anchor: here,
        extent: here,
        text: "$A" + (row + 1),
        label: "A" + (row + 1),
      },
      {
        kind: "range",
        sheetId: "notes",
        anchor: { row, column: 3 },
        extent: { row: 0, column: 1 },
        text: "'Q1 Notes'!$D$" + (row + 1) + ":B1",
        label: "B1:D" + (row + 1),
      },
      {
        kind: "range",
        sheetId: "notes",
        anchor: edge,
        extent: edge,
        text: "$XFD$1048576",
        label: "XFD1048576",
      },
      {
        kind: "range",
        sheetId: "sales",
        anchor: { row: 1, column: 0 },
        extent: { row: rows - 1, column: 1 },
        text: "Sales!A2:B" + rows,
        label: "A2:B" + rows,
      },
    );
  }
  return steps;
}

/** Compare a pre-resolved jump with submitting the same address. Alternate
 * the order after warming both paths. Record every landing so a skipped
 * intermediate jump cannot be hidden by a correct final selection. */
export function addressWorkload(rows: number) {
  const started = performance.now();
  const book = createWorkbook([
    {
      id: "sales",
      name: "Sales",
      cells: Array.from({ length: rows }, (_, row) => ({
        row,
        column: 0,
        value: row + 1,
      })),
    },
    { id: "notes", name: "Q1 Notes" },
  ]);
  const editor = createWorkbookEditor(book);
  const p = createWorkbookPresenter(editor);
  const box = createNameBox(p);
  const steps = itinerary(rows);
  type Snapshot = ReturnType<typeof p.getSnapshot>;
  const observed: Snapshot[] = [];
  const stop = p.subscribe(() => observed.push(p.getSnapshot()));
  const setupMs = performance.now() - started;
  function run(useBox: boolean) {
    observed.length = 0;
    const results: (Snapshot | undefined)[] = [];
    const start = performance.now();
    for (const step of steps) {
      if (useBox) box.input(step.text);
      results.push(useBox ? box.submit() : p.navigate(p.getSnapshot(), step));
    }
    const ms = performance.now() - start;
    if (observed.length !== steps.length)
      throw Error("Expected one publication per jump");
    for (const [i, step] of steps.entries()) {
      const state = results[i];
      if (
        !state ||
        state !== observed[i] ||
        state.sheetId !== step.sheetId ||
        state.selection.row !== step.anchor.row ||
        state.selection.column !== step.anchor.column ||
        state.extent.row !== step.extent.row ||
        state.extent.column !== step.extent.column ||
        selectionAddress(state) !== step.label
      )
        throw Error("Wrong destination at step " + i);
    }
    return ms;
  }
  function median(times: number[]) {
    const sorted = [...times].sort((a, b) => a - b);
    const mid = sorted.length / 2;
    return (sorted[mid] + sorted[mid - 1]) / 2;
  }
  try {
    run(false);
    run(true);
    const rounds = 6,
      direct: number[] = [],
      field: number[] = [];
    for (let i = 0; i < rounds; i++) {
      if (i % 2 === 0) direct.push(run(false));
      field.push(run(true));
      if (i % 2 !== 0) direct.push(run(false));
    }
    const revision = editor.getChangeRevision(),
      changes = editor.history().undo;
    if (revision || changes || editor.canRedo())
      throw Error("Navigation changed the document");
    return {
      scenario: "worksheet.addresses" as const,
      rows,
      revision,
      changes,
      setupMs,
      rounds,
      jumps: steps.length,
      switches: steps.filter(
        (step, i) => step.sheetId !== (steps[i - 1]?.sheetId ?? "sales"),
      ).length,
      reversed: steps.filter((s) => s.anchor.row > s.extent.row).length,
      selected: box.read().text,
      last: steps[2].label,
      direct,
      box: field,
      directMs: median(direct),
      boxMs: median(field),
    };
  } finally {
    stop();
    box.dispose();
    p.dispose();
  }
}

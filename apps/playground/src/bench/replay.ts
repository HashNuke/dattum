import {
  createDataGrid,
  createGridPresenter,
  SELECT_CELL_COMMAND,
  SET_FIELD_COMMAND,
  SORT_COMMAND,
  type GridPresenter,
  type Editor,
} from "@dattum/core";
import { columns, fixture, hash } from "./scenarios";

export const paths = ["core", "presenter", "dom", "react"] as const;
export type Path = (typeof paths)[number];
export const steps = [
  "select",
  "begin",
  "type",
  "commit",
  "restart",
  "replace",
  "cancel",
  "sort",
] as const;
export type Step = (typeof steps)[number];
type Timing = {
  dispatchMs: number | null;
  modelMs: number | null;
  presenterMs: number | null;
  domMs: number | null;
  frameMs: number | null;
};
export type Mount = (
  path: "dom" | "react",
  view: GridPresenter,
) => {
  act: (step: Step) => void;
  observe: (callback: () => void) => () => void;
  frame: () => Promise<void>;
  verify: (row: number, expected: string[][]) => number;
  checkDetached: () => void;
  dispose: () => void;
};
const position = { row: 100, column: 3 };
function headless(
  step: Step,
  editor: Editor,
  id: string,
  view?: GridPresenter,
) {
  switch (step) {
    case "select":
      return view
        ? view.send({ type: "select", position })
        : editor.dispatchCommand(SELECT_CELL_COMMAND, position);
    case "begin":
    case "restart":
      return view?.send({ type: "beginEdit" });
    case "type":
    case "replace":
      return view?.send({
        type: "changeDraft",
        text: step === "type" ? "502" : "999",
      });
    case "commit":
      return view
        ? view.send({ type: "commit" })
        : editor.dispatchCommand(SET_FIELD_COMMAND, {
            id,
            field: "quantity",
            value: "502",
          });
    case "cancel":
      return view?.send({ type: "cancel" });
    case "sort":
      return view
        ? view.send({ type: "sort", field: "label" })
        : editor.dispatchCommand(SORT_COMMAND, {
            field: "label",
            descending: false,
          });
  }
}

/** Instrument through public subscriptions. Probe surviving callbacks after disposal. */
function tracked<T extends Pick<Editor, "subscribe">>(source: T) {
  let active = 0,
    callbacks = 0;
  const wrapped = {
    ...source,
    subscribe(fn: () => void) {
      active++;
      const off = source.subscribe(() => {
        callbacks++;
        fn();
      });
      return () => {
        active--;
        off();
      };
    },
  };
  return { wrapped, active: () => active, callbacks: () => callbacks };
}
function verify(editor: Editor, expected: string[][], id: string) {
  const { data, selection } = editor.getState();
  const row = expected.findIndex((values) => values[0] === id);
  if (
    data.kind !== "table" ||
    data.rows.length !== expected.length ||
    selection.row !== row ||
    selection.column !== position.column
  )
    throw Error("Wrong selected record after sort");
  let code = hash(JSON.stringify([row, position.column]));
  for (let r = 0; r < data.rows.length; r++) {
    const record = data.rows[r];
    const actual = columns.map(({ field }) => record[field]);
    if (
      record.id !== expected[r][0] ||
      actual.some(
        (v, c) => v !== (r === row && c === 3 ? "502" : expected[r][c]),
      )
    )
      throw Error("Wrong result at row " + r);
    code = hash(JSON.stringify(actual), code);
  }
  return { row, digest: code.toString(16).padStart(8, "0") };
}

/** One fresh replay. Stage times are offsets from the same action start, not additive. */
export async function replay(path: Path, mount?: Mount) {
  const input = fixture(200, 42);
  const id = input.rows[position.row].id;
  const stages = {} as Record<Step, Timing>;
  let active: Timing | undefined;
  let start = performance.now();
  const editor = createDataGrid({ columns, rows: input.rows });
  const setupMs = performance.now() - start;
  const model = tracked(editor);
  let publications = 0,
    emissions = 0;
  const stop = editor.subscribe(() => {
    publications++;
    if (active) active.modelMs = performance.now() - start;
  });
  start = performance.now();
  const view = path === "core" ? undefined : createGridPresenter(model.wrapped);
  const projection = view && tracked(view);
  const unsubscribe = view?.subscribe(() => {
    emissions++;
    if (active) active.presenterMs = performance.now() - start;
  });
  let driver: ReturnType<Mount> | undefined;
  let disposeMs: number;
  let result;
  try {
    if (path === "dom" || path === "react") {
      if (!mount || !projection) throw Error("Browser mount required");
      driver = mount(path, projection.wrapped);
    }
    const mountMs = view ? performance.now() - start : null;
    if (driver) await driver.frame();
    for (const step of steps) {
      const timing: Timing = {
        dispatchMs: null,
        modelMs: null,
        presenterMs: null,
        domMs: null,
        frameMs: null,
      };
      stages[step] = timing;
      const publishes =
        step === "select" || step === "commit" || step === "sort";
      if (!view && !publishes) continue;
      const before = publications;
      const previous = emissions;
      const disconnect = driver?.observe(() => {
        timing.domMs ??= performance.now() - start;
      });
      try {
        active = timing;
        start = performance.now();
        if (driver) driver.act(step);
        else if (!headless(step, editor, id, view))
          throw Error("Rejected " + step);
        timing.dispatchMs = performance.now() - start;
        if (driver) {
          await driver.frame();
          timing.frameMs = performance.now() - start;
        }
      } finally {
        disconnect?.();
        active = undefined;
      }
      if (
        publications - before !== Number(publishes) ||
        (view && emissions - previous !== 1)
      )
        throw Error("Wrong event count for " + step);
      const draft = view?.getSnapshot().draft;
      const expectedText =
        step === "type"
          ? "502"
          : step === "replace"
            ? "999"
            : step === "begin"
              ? input.matrix[position.row][3]
              : step === "restart"
                ? "502"
                : undefined;
      if (view && draft?.text !== expectedText)
        throw Error("Incorrect draft after " + step);
    }
    const { row, digest } = verify(editor, input.sorted, id);
    const mountedCells = driver?.verify(row, input.sorted) ?? null;
    result = {
      path,
      setupMs,
      mountMs,
      publications,
      emissions: view ? emissions : null,
      stages,
      mountedCells,
      focus: driver ? "selected" : null,
      inputDigest: input.digest,
      digest,
      domListenerCount: null,
    };
  } finally {
    const cleanup = performance.now();
    try {
      driver?.dispose();
    } finally {
      unsubscribe?.();
      view?.dispose();
      stop();
    }
    disposeMs = performance.now() - cleanup;
  }
  const calls = model.callbacks();
  editor.dispatchCommand(SET_FIELD_COMMAND, {
    id,
    field: "quantity",
    value: "probe",
  });
  const after = editor.getState().data;
  if (
    after.kind !== "table" ||
    after.rows.find((record) => record.id === id)?.quantity !== "probe"
  )
    throw Error("Cleanup probe was intercepted");
  driver?.checkDetached();
  const leakedCallbacks = model.callbacks() - calls;
  if (leakedCallbacks || model.active() || projection?.active())
    throw Error("Subscription leak after disposal");
  return { ...result, disposeMs, leakedCallbacks };
}
export type Replay = Awaited<ReturnType<typeof replay>>;

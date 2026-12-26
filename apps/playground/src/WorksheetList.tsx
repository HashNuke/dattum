import {
  address,
  createWorksheetList,
  type FilterView,
  type WorkbookPresenter,
} from "@dattam/core";
import { FilterGrid } from "@dattam/react";
import { ArrowLeft, Redo2, Undo2 } from "lucide-react";
import { useLayoutEffect, useRef, useState, useSyncExternalStore } from "react";
import { WorksheetPane } from "./WorksheetPane";
import "./worksheet-list.css";

export type ListSession = { name: string; range: string; view: FilterView };
type State = ReturnType<WorkbookPresenter["getSnapshot"]>;

/** Suggest a finite highlighted block, or the starter records without totals. */
export function suggestedRange(
  { range, wholeColumns, wholeRows, sheetId }: State,
  sample: boolean,
) {
  if (wholeColumns || wholeRows) return "";
  const { row, column, rows, columns } = range;
  if (rows === 1 && columns === 1)
    return sample
      ? sheetId === "sales"
        ? "A1:G9"
        : sheetId === "inventory"
          ? "A1:E5"
          : ""
      : "";
  return (
    address(range) +
    ":" +
    address({ row: row + rows - 1, column: column + columns - 1 })
  );
}

type ListSetup = {
  presenter: WorkbookPresenter;
  sample: boolean;
  open: (list: ListSession) => void;
  close: () => void;
};
export function ListPane(props: ListSetup) {
  const { presenter } = props;
  const state = useSyncExternalStore(
    presenter.subscribe,
    presenter.getSnapshot,
  );
  return <ListForm key={state.sheetId} state={state} {...props} />;
}
function ListForm({
  presenter,
  sample,
  open,
  close,
  state,
}: ListSetup & { state: State }) {
  const selected = suggestedRange(state, sample);
  const [custom, setCustom] = useState<string>();
  const [header, setHeader] = useState(true);
  const [error, setError] = useState("");
  const name = state.book.sheets.find(
    (sheet) => sheet.id === state.sheetId,
  )!.name;
  const range = custom ?? selected;
  return (
    <WorksheetPane title="Sort and filter" close={close}>
      <form
        onSubmit={(event) => {
          event.preventDefault();
          try {
            const normalized = range.trim().toUpperCase();
            if (state !== presenter.getSnapshot())
              throw Error("Selection changed. Check the range and try again.");
            const view = createWorksheetList(presenter, {
              range: normalized,
              header,
            });
            open({ name, range: normalized, view });
          } catch (e) {
            setError(e instanceof Error ? e.message : "Choose another range.");
          }
        }}
      >
        <label>
          List range
          <input
            type="text"
            placeholder="A1:G9"
            value={range}
            onChange={(event) => {
              setError("");
              setCustom(event.target.value);
            }}
          />
        </label>
        <label className="list-check">
          <input
            type="checkbox"
            checked={header}
            onChange={(event) => setHeader(event.target.checked)}
          />
          First row has headers
        </label>
        {sample && state.sheetId === "sales" && range === "A1:G9" && (
          <p>Sales rows 2–9 are included. The totals stay on the sheet.</p>
        )}
        <p>Sorting and filters only affect this view. Edits update {name}.</p>
        {error && <p role="alert">{error}</p>}
        <div className="pane-actions">
          <button type="button" onClick={close}>
            Cancel
          </button>
          <button
            type="submit"
            className="pane-primary"
            disabled={state.mode !== "navigate"}
          >
            Open list
          </button>
        </div>
      </form>
    </WorksheetPane>
  );
}

/** Keep the worksheet mounted behind the list so scroll, selection and history survive. */
export function WorksheetList({
  session: { name, range, view },
  presenter,
  close,
}: {
  session: ListSession;
  presenter: WorkbookPresenter;
  close: () => void;
}) {
  const panel = useRef<HTMLElement>(null);
  const state = useSyncExternalStore(
    presenter.subscribe,
    presenter.getSnapshot,
  );
  const list = useSyncExternalStore(view.subscribe, view.getSnapshot);
  const disabled =
    list.editing || list.status !== "live" || state.mode !== "navigate";
  function focusList() {
    const node = panel.current;
    const target =
      node?.querySelector<HTMLElement>('td[tabindex="0"]') ??
      node?.querySelector("button");
    target?.focus({ preventScroll: true });
  }
  useLayoutEffect(focusList, [view, list.status]);
  function history(run: () => void) {
    if (disabled || view.getSnapshot().editing) return;
    run();
    // Disabling a focused history button sends focus to the document body.
    // A structural undo may also have retired the entire list.
    focusList();
  }
  return (
    <section
      className="worksheet-list"
      aria-label="Worksheet list"
      ref={panel}
      onKeyDown={(event) => {
        if (
          event.defaultPrevented ||
          event.nativeEvent.isComposing ||
          view.getSnapshot().editing ||
          !(event.target instanceof HTMLElement) ||
          event.target.closest("form")
        )
          return;
        if (event.key === "Escape") {
          event.preventDefault();
          close();
        } else if (
          !disabled &&
          (event.ctrlKey || event.metaKey) &&
          event.key.toLowerCase() === "z"
        ) {
          event.preventDefault();
          history(event.shiftKey ? presenter.redo : presenter.undo);
        }
      }}
    >
      <div className="list-heading">
        <button type="button" disabled={list.editing} onClick={close}>
          <ArrowLeft size={16} />
          Back to sheet
        </button>
        <strong>
          {name} · {range}
        </strong>
        <button
          aria-label="Undo"
          title="Undo"
          disabled={disabled || !state.canUndo}
          onClick={() => history(presenter.undo)}
        >
          <Undo2 size={17} />
        </button>
        <button
          aria-label="Redo"
          title="Redo"
          disabled={disabled || !state.canRedo}
          onClick={() => history(presenter.redo)}
        >
          <Redo2 size={17} />
        </button>
        <span>
          {list.editing
            ? "Enter to save · Escape to cancel"
            : "Click a heading to sort. Edits update the sheet."}
        </span>
      </div>
      {state.error && <p role="alert">{state.error}</p>}
      <FilterGrid view={view} />
    </section>
  );
}

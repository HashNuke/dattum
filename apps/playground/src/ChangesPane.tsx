import { ArrowRight } from "lucide-react";
import {
  useLayoutEffect,
  useState,
  useRef,
  useSyncExternalStore,
  type RefObject,
} from "react";
import { visibleSheets, type WorksheetChanges } from "@dattum/core";
import { bindDirtyMarkers } from "./markers";
import { WorksheetPane } from "./WorksheetPane";
import type { Workspace, WorkspaceDocument } from "./workspace";
import "./worksheet-changes.css";

/** Keep optional markers visible after the pane closes, even across a remount. */
export function useChangeMarkers(
  host: RefObject<HTMLElement | null>,
  changes: WorksheetChanges,
) {
  const marked = useSyncExternalStore(
    changes.subscribe,
    () => changes.getSnapshot().marked,
  );
  useLayoutEffect(() => {
    if (marked && host.current) return bindDirtyMarkers(host.current, changes);
  }, [marked, host, changes]);
}

export function ChangesPane({
  store,
  doc,
  close,
  reveal,
}: {
  store: Workspace;
  doc: WorkspaceDocument;
  close: () => void;
  reveal: () => void;
}) {
  const { presenter, changes } = doc;
  const view = useSyncExternalStore(presenter.subscribe, presenter.getSnapshot);
  const state = useSyncExternalStore(changes.subscribe, changes.getSnapshot);
  const [picked, pick] = useState<string>();
  useLayoutEffect(() => pick(undefined), [view.sheetId]);
  const markers = useRef<HTMLInputElement>(null);
  const cancel = useRef<HTMLButtonElement>(null);
  const start = useRef<HTMLButtonElement>(null);
  const returning = useRef(false);
  const [pending, confirm] = useState<{
    state: typeof state;
    view: typeof view;
  }>();
  const [error, warn] = useState("");
  const sheets = visibleSheets(view.book);
  const sheetId =
    picked && sheets.some((s) => s.id === picked) ? picked : view.sheetId;
  const ready = view.mode === "navigate" && view.revision === state.revision;
  const confirming = ready && pending?.state === state && pending.view === view;
  useLayoutEffect(
    () => (confirming ? store.holdActivation(doc) : undefined),
    [confirming, store, doc],
  );
  useLayoutEffect(() => {
    if (confirming) cancel.current?.focus();
    else if (returning.current) {
      returning.current = false;
      start.current?.focus();
    }
  }, [confirming]);
  const count = changes.sheetCount(sheetId);
  const entries = changes.list(sheetId);
  const flags = [
    state.formatting && "Formatting",
    state.layout && "Layout",
    state.conditions && "Conditional formatting",
    state.tables && "Tables",
    state.sheets && "Sheet added or removed",
    state.visibility && "Sheet visibility",
  ].filter(Boolean);
  return (
    <WorksheetPane title="Review changes" close={close} focusControl>
      <div className="worksheet-changes">
        <strong role="status">
          {state.count
            ? state.count +
              (state.count === 1 ? " cell changed" : " cells changed")
            : state.dirty
              ? "Workbook settings changed"
              : "No changes"}
        </strong>
        {state.hiddenCells > 0 && (
          <p>
            {state.hiddenCells}{" "}
            {state.hiddenCells === 1
              ? "changed cell on a hidden worksheet"
              : "changed cells on hidden worksheets"}{" "}
            included in the total and the baseline.
          </p>
        )}
        {!!flags.length && (
          <div className="change-flags">{flags.join(" · ")}</div>
        )}
        <label>
          <input
            type="checkbox"
            ref={markers}
            checked={state.marked}
            onChange={(e) => changes.setMarked(e.target.checked)}
          />
          Mark changed cells
        </label>
        <label>
          Worksheet
          <select
            value={sheetId}
            onChange={(e) => {
              pick(e.target.value);
              warn("");
            }}
          >
            {sheets.map((s) => (
              <option key={s.id} value={s.id}>
                {s.name} ({changes.sheetCount(s.id)})
              </option>
            ))}
          </select>
        </label>
        {count > entries.length && (
          <p>
            Showing {entries.length} of {count} changed cells.
          </p>
        )}
        {state.count > 0 && !count && (
          <p>No changed cells on this worksheet.</p>
        )}
        {error && <p role="alert">{error}</p>}
        {!ready && <p>Finish editing or reviewing the paste to continue.</p>}
        {count > 0 && (
          <div className="change-list">
            <div className="change-line">
              <span>Cell</span>
              <span>Before</span>
              <span>Current</span>
            </div>
            {entries.map((entry) => (
              <button
                type="button"
                className="change-line"
                key={entry.address}
                aria-label={"Go to " + entry.address}
                aria-description={
                  "Before " + entry.previous + ". Current " + entry.current
                }
                disabled={!ready}
                onClick={() => {
                  if (
                    store.getSnapshot().active !== doc ||
                    !changes.jump(entry)
                  ) {
                    warn("The worksheet changed. Choose a cell again.");
                    return;
                  }
                  pick(undefined);
                  warn("");
                  reveal();
                }}
              >
                <span>{entry.address}</span>
                <span>{entry.previous}</span>
                <ArrowRight size={14} aria-hidden="true" />
                <span>{entry.current}</span>
              </button>
            ))}
          </div>
        )}
        <div className="change-baseline">
          {confirming ? (
            <>
              <p>
                Use this workbook as the baseline for all sheets? Undo history
                stays available. This won’t save a file.
              </p>
              <div className="pane-actions">
                <button
                  ref={cancel}
                  onClick={() => {
                    returning.current = true;
                    confirm(undefined);
                  }}
                >
                  Cancel
                </button>
                <button
                  className="pane-primary"
                  onClick={() => {
                    const accepted =
                      store.getSnapshot().active === doc &&
                      presenter.getSnapshot() === pending.view &&
                      changes.accept(pending.state);
                    markers.current?.focus();
                    confirm(undefined);
                    warn(
                      accepted ? "" : "The workbook changed. Review it again.",
                    );
                  }}
                >
                  Confirm baseline
                </button>
              </div>
            </>
          ) : (
            <button
              ref={start}
              disabled={!state.dirty || !ready}
              onClick={() => {
                warn("");
                confirm({ state, view });
              }}
            >
              Set new baseline
            </button>
          )}
          <p>
            Compares stored values and formulas by address since opening this
            workbook or setting a baseline. Moving rows can change many
            addresses.
          </p>
          <p>
            Recalculated results and view settings are excluded. Downloading a
            file leaves the baseline unchanged.
          </p>
        </div>
      </div>
    </WorksheetPane>
  );
}

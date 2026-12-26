import { DirtyPanel } from "./DirtyPanel";
import { CopyPanel } from "./CopyPanel";
import { OrderedRange } from "./OrderedRange";
import { useLayoutEffect, useRef, useState, useSyncExternalStore } from "react";
import {
  address,
  registerCopyPolicy,
  readStoredCell,
  createWorkbookPresenter,
  type WorkbookPresenter,
  type WorkbookEditor,
} from "@dattam/core";
import { WorksheetGrid } from "@dattam/react";
import { historyPaste } from "./bench/history";
import { browserEnvironment, downloadJson } from "./bench/browser";

import { mountWorksheet } from "@dattam/dom";
import { inventory, installRestock, stockRule, RESTOCK } from "./inventory";
function Plain({ presenter }: { presenter: WorkbookPresenter }) {
  const ref = useRef<HTMLDivElement>(null);
  useLayoutEffect(
    () => mountWorksheet(ref.current!, { presenter, rows: 10, columns: 5 }),
    [presenter],
  );
  return <div ref={ref} />;
}
export function Ranges() {
  const [editor] = useState(inventory);
  const [presenter, set] = useState<WorkbookPresenter>();
  useLayoutEffect(() => {
    const p = createWorkbookPresenter(editor);
    p.select({ row: 1, column: 1 });
    set(p);
    return () => p.dispose();
  }, [editor]);
  return presenter ? <Example editor={editor} presenter={presenter} /> : null;
}
function Example({
  presenter,
  editor,
}: {
  presenter: WorkbookPresenter;
  editor: WorkbookEditor;
}) {
  const state = useSyncExternalStore(
    presenter.subscribe,
    presenter.getSnapshot,
  );
  useLayoutEffect(
    () => registerCopyPolicy(presenter, (t) => t.sheetId === "inventory"),
    [presenter],
  );
  const host = useRef<HTMLElement>(null);
  const [text, setText] = useState("31\t12\n18\t14");
  const history = editor.history();
  const [mode, choose] = useState("react");
  const [toolbar, toggle] = useState(true);
  const [rule, validate] = useState(true);
  const [feedback, setFeedback] = useState<{
    snapshot: typeof state;
    message: string;
  }>();
  const report = (message: string) =>
    setFeedback({ snapshot: presenter.getSnapshot(), message });
  useLayoutEffect(() => installRestock(editor), [editor]);
  useLayoutEffect(
    () => (rule ? editor.registerValidator(stockRule) : undefined),
    [rule, editor],
  );
  const target = { sheetId: state.sheetId, row: state.selection.row };
  const disabled =
    state.mode !== "navigate" || target.row < 1 || target.row > 4;
  function attempt(command: boolean) {
    try {
      if (command) {
        if (!editor.dispatchCommand(RESTOCK, target))
          throw Error("Choose a numeric stock cell");
      } else
        editor.apply(state.revision, [{ ...target, column: 1, value: -1 }]);
      report(
        editor.getWorkbook().revision === state.revision
          ? "Stock unchanged"
          : command
            ? "Restocked"
            : "API accepted −1",
      );
    } catch (e) {
      report(
        (command ? "Action blocked · " : "API blocked · ") +
          (e instanceof Error ? e.message : String(e)),
      );
    }
  }
  return (
    <>
      <div className="file-bar">
        <label>
          Host{" "}
          <select
            aria-label="Host"
            value={mode}
            onChange={(e) => choose(e.target.value)}
          >
            <option value="react">React preset</option>
            <option value="js">Plain JS</option>
          </select>
        </label>
        <label>
          <input
            type="checkbox"
            checked={rule}
            onChange={(e) => {
              validate(e.target.checked);
              report("");
            }}
          />
          Stock rule
        </label>
        <label>
          <input
            type="checkbox"
            checked={toolbar}
            onChange={(e) => toggle(e.target.checked)}
          />
          Toolbar
        </label>
        {toolbar && (
          <button disabled={disabled} onClick={() => attempt(true)}>
            Restock +10
          </button>
        )}
        <button disabled={disabled} onClick={() => attempt(false)}>
          Try −1 via API
        </button>
        <span>{feedback?.snapshot === state ? feedback.message : ""}</span>
      </div>
      <section ref={host}>
        <div className="work">
          <div className="bar">
            <h1>Inventory</h1>
            <span>Revision {state.revision}</span>
          </div>
          {mode === "react" ? (
            <WorksheetGrid presenter={presenter} rows={10} columns={5} />
          ) : (
            <Plain presenter={presenter} />
          )}
          <DirtyPanel editor={editor} host={host} />
          <CopyPanel view={presenter} source />
          <OrderedRange
            presenter={presenter}
            focus={() =>
              host.current
                ?.querySelector<HTMLTextAreaElement>(".dattam-sheet textarea")
                ?.select()
            }
          />
        </div>
        <aside className="ranges">
          <p>
            Double-click A2. Use Ctrl+Enter or ⌘+Enter for a line break. Enter
            saves and Escape cancels.
          </p>
          <p>
            Stored value{" "}
            <code>
              {JSON.stringify(
                readStoredCell(state.book.sheets[0], state.selection),
              ) ?? "blank"}
            </code>
          </p>
          <h2>Range inspector</h2>
          <p>
            Shift-click C3 from B2 or use Shift and the arrow keys. Paste from
            your clipboard or preview this sample.
          </p>
          <label>
            Tab-separated values
            <textarea
              rows={3}
              value={text}
              disabled={state.mode !== "navigate"}
              onChange={(e) => setText(e.target.value)}
            />
          </label>
          <button
            disabled={state.mode !== "navigate"}
            onClick={() => {
              if (presenter.previewPaste(text))
                host.current
                  ?.querySelector<HTMLElement>('td[tabindex="0"]')
                  ?.focus();
            }}
          >
            Preview paste
          </button>
          <dl>
            {Object.entries({
              Selection: presenter.project(1, 1).label,
              Mode: state.mode,
              Selected: state.band.count,
              Anchor: address(state.selection),
              Extent: address(state.extent),
              Undo: history.undo,
              Redo: history.redo,
              "Retained cells": history.cells,
            }).map(([k, v]) => (
              <div key={k}>
                <dt>{k}</dt>
                <dd>{v}</dd>
              </div>
            ))}
          </dl>
          <p>
            Column D contains protected formula caches.{" "}
            {state.revision
              ? "Results may be stale."
              : "Results are unverified."}
          </p>
        </aside>
      </section>
      <History />
    </>
  );
}
function History() {
  const [report, setReport] = useState<
    ReturnType<typeof historyPaste> & {
      environment: ReturnType<typeof browserEnvironment>;
    }
  >();
  const [error, setError] = useState("");
  function run(rows: 100 | 1000) {
    setError("");
    setReport(undefined);
    try {
      setReport({ environment: browserEnvironment(), ...historyPaste(rows) });
    } catch (e) {
      setError(String(e));
    }
  }
  return (
    <div className="presentation">
      <div className="controls">
        <h1>Paste benchmark</h1>
        {([100, 1000] as const).map((n) => (
          <button key={n} onClick={() => run(n)}>
            Run {n} × 10
          </button>
        ))}
      </div>
      {error && <p role="alert">{error}</p>}
      {report ? (
        <>
          <p>
            {report.checked} checks passed · {report.notifications} publications
            · {report.history.cells} cells in one undo batch
          </p>
          <dl>
            {Object.entries(report.timings).map(([stage, ms]) => (
              <div key={stage}>
                <dt>{stage}</dt>
                <dd>{ms.toFixed(2)} ms</dd>
              </div>
            ))}
          </dl>
          <p>
            <button onClick={() => downloadJson(report, "history-paste")}>
              Download JSON
            </button>
          </p>
        </>
      ) : (
        <p>
          Time a single preview, commit, undo and redo in a separate workbook.
        </p>
      )}
    </div>
  );
}

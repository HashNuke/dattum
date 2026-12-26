import { useLayoutEffect, useRef, useState, useSyncExternalStore } from "react";
import {
  createSpreadsheet,
  createWorkbook,
  createWorkbookPresenter,
  type WorkbookPresenter,
  type WorkbookEditor,
} from "@dattam/core";
import { WorksheetGrid } from "@dattam/react";
import { historyPaste } from "./bench/history";
import { browserEnvironment, downloadJson } from "./bench/browser";

function inventory() {
  const sample = [
    ["Product", "Stock", "Reserved", "Status", "Location"],
    ["Lamp", 24, 4, { formula: "B2-C2", cached: 20 }, "Studio"],
    ["Tray", 16, 1, { formula: "B3-C3", cached: 15 }, "Warehouse"],
    ["Mirror", 8, 5, { formula: "B4-C4", cached: 3 }, "Showroom"],
    ["Clock", 32, 7, { formula: "B5-C5", cached: 25 }, "Studio"],
  ];
  return createSpreadsheet({
    workbook: createWorkbook([
      {
        name: "Inventory",
        id: "inventory",
        cells: sample.flatMap((values, row) =>
          values.map((value, column) => ({ row, column, value })),
        ),
      },
    ]),
  });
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
  const host = useRef<HTMLElement>(null);
  const [text, setText] = useState("31\t12\n18\t14");
  const history = editor.history();
  return (
    <>
      <section ref={host}>
        <div className="work">
          <div className="bar">
            <h1>Inventory</h1>
            <span>Revision {state.revision}</span>
          </div>
          <WorksheetGrid presenter={presenter} rows={10} columns={5} />
        </div>
        <aside className="ranges">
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

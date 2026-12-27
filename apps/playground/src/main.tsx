import { DeveloperDetails } from "./DeveloperDetails";
import { Embedding } from "./Embedding";
import { Collaboration } from "./Collaboration";
import { Filters } from "./Filters";
import { Contents, visit, useExample, TaskSteps } from "./Contents";
import { Spreadsheet, useWorkspace } from "./Spreadsheet";
import { examplesByRoute } from "./routes";

import { Pivots } from "./Pivots";
import { Formatting } from "./Formatting";
import { FormulaPanel } from "./FormulaPanel";
import { AgentTools } from "./AgentTools";
import { Presence } from "./Presence";
import { CopyPanel } from "./CopyPanel";
import { Strict } from "./Strict";
import { Ranges } from "./Ranges";
import { WorkbookPanel } from "./WorkbookPanel";
import { StrictMode, useLayoutEffect, useState } from "react";
import { createRoot } from "react-dom/client";
import {
  address,
  createGridPresenter,
  type GridPresenter,
  createDataGrid,
  createSpreadsheet,
  fieldAt,
  readCell,
  SORT_COMMAND,
} from "@dattum/core";
import { Grid, DattumProvider, useEditor, useEditorState } from "@dattum/react";
import "@dattum/dom/style.css";
import "@dattum/dom/formula.css";
import "@dattum/dom/name-box.css";
import "@dattum/dom/toolbar.css";
import "@dattum/dom/compact.css";
import "@dattum/dom/view.css";
import "./style.css";
import { Presentation } from "./Presentation";

import { BenchmarkPanel } from "./bench/Panel";
const columns = ["Item", "Material", "Color", "Stock", "Location"].map(
  (title) => ({ title, field: title.toLowerCase() }),
);
const inventory = [
  ["Table lamp", "Steel", "Cobalt", "24", "Studio"],
  ["Desk tray", "Oak", "Natural", "16", "Warehouse"],
  ["Floor mirror", "Aluminum", "Silver", "8", "Showroom"],
  ["Wall clock", "Ash", "Black", "32", "Studio"],
  ["Side table", "Walnut", "Chestnut", "12", "Showroom"],
  ["Task chair", "Mesh", "Graphite", "20", "Warehouse"],
  ["Bookend", "Marble", "Ivory", "46", "Studio"],
  ["Coat rack", "Steel", "Olive", "9", "Warehouse"],
  ["Pendant light", "Glass", "Amber", "15", "Showroom"],
  ["Storage box", "Felt", "Slate", "38", "Studio"],
];
function examples() {
  return {
    spreadsheet: createSpreadsheet({
      initialData: [columns.map((c) => c.title), ...inventory],
    }),
    table: createDataGrid({
      columns,
      rows: inventory.map((values, i) => ({
        id: "sku-" + (101 + i),
        ...Object.fromEntries(
          columns.map(({ field }, j) => [field, values[j]]),
        ),
      })),
    }),
  };
}

function Inspector() {
  const state = useEditorState();
  const { data, selection } = state;
  const target =
    data.kind === "table"
      ? fieldAt(data, selection)
      : { address: address(selection) };
  return (
    <aside>
      <h2>State inspector</h2>
      <h3>Selection</h3>
      <dl>
        {Object.entries(target).map(([key, value]) => (
          <div key={key}>
            <dt>{key}</dt>
            <dd>{value}</dd>
          </div>
        ))}
        <div>
          <dt>value</dt>
          <dd>{JSON.stringify(readCell(state, selection))}</dd>
        </div>
      </dl>
      <h3>{data.kind === "table" ? "Selected record" : "Selected row"}</h3>
      <pre>
        {JSON.stringify(
          data.kind === "table"
            ? data.rows[selection.row]
            : Object.fromEntries(
                Object.entries(data.cells).filter(
                  ([key]) =>
                    key.match(/\d+$/)?.[0] === String(selection.row + 1),
                ),
              ),
          null,
          2,
        )}
      </pre>
    </aside>
  );
}
function Sort() {
  const editor = useEditor();
  const descending = useEditorState().sort?.descending === false;
  return (
    <button
      onClick={() => {
        editor.dispatchCommand(SORT_COMMAND, { field: "item", descending });
      }}
    >
      Sort item {descending ? "Z–A" : "A–Z"}
    </button>
  );
}
function App() {
  const [editors] = useState(examples);
  const mode = useExample();
  const example = mode && examplesByRoute[mode];
  const [presenterEditor] = useState(() => examples().table);
  const workspace = useWorkspace(mode === "workspace");
  return (
    <>
      {mode !== "workspace" && (
        <header>
          <svg width="26" height="26" viewBox="0 0 26 26" aria-hidden="true">
            <rect width="26" height="26" rx="6" fill="#285ed5" />
            <path
              fill="white"
              d="M5 6h16v4H5zm0 6h4v8H5zm6 0h4v8h-4zm6 0h4v8h-4z"
            />
          </svg>
          Dattum{" "}
          {example && (
            <>
              <span>{example.title}</span>
              <nav className="example-links" aria-label="Playgrounds">
                <a
                  className="home-link"
                  href={examplesByRoute.workspace.path}
                  onClick={visit}
                >
                  Return to Spreadsheet
                </a>
                <a className="home-link" href="/" onClick={visit}>
                  All playgrounds
                </a>
              </nav>
              {example.audience === "task" && (
                <TaskSteps key={mode} example={example} />
              )}
            </>
          )}
        </header>
      )}
      <main
        aria-label={mode === "workspace" ? workspace?.active.name : undefined}
        tabIndex={-1}
        className={mode === "workspace" ? "workspace-main" : undefined}
      >
        <WorkbookPanel active={mode === "spreadsheet"}>
          {!mode ? (
            <Contents />
          ) : mode === "workspace" ? (
            workspace && (
              <Spreadsheet
                store={workspace.store}
                toolbar={workspace.toolbar}
                document={workspace.active}
                documents={workspace.documents}
                notice={workspace.notice}
              />
            )
          ) : mode === "filters" ? (
            <Filters />
          ) : mode === "pivots" ? (
            <Pivots />
          ) : mode === "formatting" ? (
            <Formatting />
          ) : mode === "formulas" ? (
            <FormulaPanel />
          ) : mode === "agents" ? (
            <AgentTools />
          ) : mode === "collaboration" ? (
            <Collaboration />
          ) : mode === "embedding" ? (
            <Embedding />
          ) : mode === "presence" ? (
            <Presence />
          ) : mode === "strict" ? (
            <Strict />
          ) : mode === "ranges" ? (
            <Ranges />
          ) : mode === "presenter" ? (
            <Presentation editor={presenterEditor} />
          ) : mode === "bench" ? (
            <BenchmarkPanel />
          ) : (
            <>
              <DattumProvider editor={editors[mode]}>
                <section
                  className={
                    mode === "spreadsheet" ? "sample-workbook" : undefined
                  }
                >
                  <div className="work">
                    <div className="bar">
                      <h1>Studio inventory</h1>
                      {mode === "table" && <Sort />}
                    </div>
                    <GridWithCopy />
                  </div>
                  {mode === "table" && <Inspector />}
                </section>
                {mode === "spreadsheet" && (
                  <DeveloperDetails>
                    <Inspector />
                  </DeveloperDetails>
                )}
              </DattumProvider>
              <footer>
                <span>
                  <kbd>← ↑ ↓ →</kbd> Navigate
                </span>
                <span>Type to replace or double-click to edit</span>
                <span>
                  <kbd>Enter</kbd> Commit
                </span>
                <span>
                  <kbd>Esc</kbd> Cancel
                </span>
              </footer>
            </>
          )}
        </WorkbookPanel>
      </main>
    </>
  );
}
createRoot(document.getElementById("root")!).render(
  <StrictMode>
    <App />
  </StrictMode>,
);

function GridWithCopy() {
  const editor = useEditor();
  const [view, setView] = useState<GridPresenter>();
  useLayoutEffect(() => {
    const p = createGridPresenter(editor);
    setView(p);
    return () => p.dispose();
  }, [editor]);
  return view?.editor === editor ? (
    <>
      <Grid presenter={view} />
      <CopyPanel view={view} />
    </>
  ) : null;
}

import {
  confirmDeletion,
  DeletionDialog,
  type DeletionRequest,
} from "./DeletionDialog";
import { PivotPane } from "./PivotPane";
import { TablePane } from "./TablePane";
import {
  bindFormulaHighlights,
  bindWorksheetView,
  createWorksheetToolbar,
} from "@dattam/dom";
import { TracePane } from "./TracePane";
import { ListPane, WorksheetList, type ListSession } from "./WorksheetList";
import { StepList } from "./Contents";
import { blankSteps, examplesByRoute } from "./routes";
import { useLayoutEffect, useRef, useState, useSyncExternalStore } from "react";
import { WorksheetGrid } from "@dattam/react";
import { sheetMenus, type WorksheetTool } from "./sheet-menus";
import {
  createWorkspace,
  type Workspace,
  type WorkspaceDocument,
} from "./workspace";

/** The app owns the documents, so visiting another playground only unmounts the renderer. */
export function useWorkspace() {
  const [workspace, set] = useState<
    {
      store: Workspace;
      toolbar: ReturnType<typeof createWorksheetToolbar>;
    } & ReturnType<Workspace["getSnapshot"]>
  >();
  useLayoutEffect(() => {
    const store = createWorkspace();
    const toolbar = createWorksheetToolbar();
    const update = () => set({ store, toolbar, ...store.getSnapshot() });
    const stop = store.subscribe(update);
    update();
    return () => {
      stop();
      store.dispose();
    };
  }, []);
  return workspace;
}

export function Spreadsheet({
  store,
  toolbar,
  document: doc,
  documents,
}: {
  store: Workspace;
  toolbar: ReturnType<typeof createWorksheetToolbar>;
  document: WorkspaceDocument;
  documents: readonly WorkspaceDocument[];
}) {
  const host = useRef<HTMLDivElement>(null);
  const lastField = useRef<HTMLTextAreaElement | null>(null);
  const guide = useRef<HTMLDialogElement>(null);
  const [deletion, setDeletion] = useState<DeletionRequest>();
  const [menus, setMenus] = useState<ReturnType<typeof sheetMenus>>();
  const { presenter } = doc;
  const [list, setList] = useState<ListSession>();
  const [tool, setTool] = useState<{
    kind: WorksheetTool;
    visit: number;
  }>();
  useLayoutEffect(() => {
    const controller = new AbortController();
    setMenus(
      sheetMenus(
        controller.signal,
        toolbar,
        store,
        doc,
        documents,
        confirmDeletion(controller.signal, setDeletion),
        () => guide.current?.showModal(),
        (kind) =>
          setTool((current) => ({
            kind,
            visit: (current?.visit ?? 0) + 1,
          })),
      ),
    );
    return () => controller.abort();
  }, [store, doc, documents, toolbar]);
  // File navigation mounts a new surface after the previous menu closes.
  // Resume the shared draft or active coordinate instead of losing keyboard focus.
  useLayoutEffect(() => {
    if (!menus) return;
    const editing = presenter.getSnapshot().mode === "edit";
    const field = host.current?.querySelector<HTMLElement>(
      editing ? ".dattam-value-bar textarea" : 'td[tabindex="0"]',
    );
    field?.focus();
    if (field instanceof HTMLTextAreaElement)
      field.setSelectionRange(field.value.length, field.value.length);
  }, [menus, presenter]);
  function focusSelection() {
    const hostNode = host.current;
    if (!hostNode) return;
    const field =
      presenter.getSnapshot().mode === "edit" && lastField.current?.isConnected
        ? lastField.current
        : hostNode.querySelector<HTMLElement>('td[tabindex="0"]');
    field?.focus({ preventScroll: true });
    field?.scrollIntoView({ block: "nearest", inline: "nearest" });
  }
  useLayoutEffect(() => {
    // Narrowing the viewport to make room for a tool can hide the selection.
    if (tool)
      host.current
        ?.querySelector('td[tabindex="0"]')
        ?.scrollIntoView({ block: "nearest", inline: "nearest" });
  }, [tool]);
  const returning = useRef(false);
  useLayoutEffect(() => {
    if (list) return () => list.view.dispose();
    if (returning.current) {
      returning.current = false;
      focusSelection();
    }
  }, [list]);
  function closeTool() {
    setTool(undefined);
    focusSelection();
  }
  return (
    <div className="workspace-body">
      <div
        className="workspace-sheet dattam-compact"
        inert={!!list}
        ref={host}
        onFocusCapture={(event) => {
          if (event.target instanceof HTMLTextAreaElement)
            lastField.current = event.target;
        }}
      >
        {menus && (
          <WorksheetGrid
            presenter={presenter}
            menus={menus}
            highlight={bindFormulaHighlights}
            view={bindWorksheetView}
            rows={80}
            columns={26}
          />
        )}
        <SheetStatus document={doc} />
        {deletion && <DeletionDialog {...deletion} />}
        <dialog
          ref={guide}
          aria-label="Spreadsheet steps"
          className="workspace-guide"
        >
          <StepList
            example={doc.id === 0 ? examplesByRoute.workspace : blankSteps}
          />
          <form method="dialog">
            <button type="submit">Hide steps</button>
          </form>
        </dialog>
      </div>
      {list && (
        <WorksheetList
          session={list}
          presenter={presenter}
          close={() => {
            returning.current = true;
            setList(undefined);
          }}
        />
      )}
      {tool &&
        (tool.kind === "list" ? (
          <ListPane
            key={tool.visit}
            presenter={presenter}
            sample={doc.id === 0}
            close={closeTool}
            open={(session) => {
              setTool(undefined);
              setList(session);
            }}
          />
        ) : tool.kind === "pivot" ? (
          <PivotPane
            key={tool.visit}
            presenter={presenter}
            close={closeTool}
            sample={doc.id === 0}
            reveal={focusSelection}
          />
        ) : tool.kind === "createTable" || tool.kind === "tables" ? (
          <TablePane
            key={tool.visit}
            presenter={presenter}
            create={tool.kind === "createTable"}
            close={closeTool}
            sample={doc.id === 0}
            reveal={focusSelection}
          />
        ) : (
          <TracePane
            presenter={presenter}
            key={tool.visit}
            initial={tool.kind}
            reveal={focusSelection}
            close={closeTool}
          />
        ))}
    </div>
  );
}

function SheetStatus({ document: doc }: { document: WorkspaceDocument }) {
  const { presenter } = doc;
  const state = useSyncExternalStore(
    presenter.subscribe,
    presenter.getSnapshot,
  );
  return (
    <footer>
      <nav aria-label="Worksheets">
        {state.book.sheets.map((sheet) => (
          <button
            type="button"
            key={sheet.id}
            aria-pressed={state.sheetId === sheet.id}
            disabled={state.mode !== "navigate"}
            onClick={() => presenter.activate(sheet.id)}
          >
            {sheet.name}
          </button>
        ))}
      </nav>
      <span>
        {state.mode === "edit"
          ? "Enter to save · Escape to cancel"
          : state.mode === "review"
            ? "Confirm or cancel the paste before switching sheets"
            : "Type to replace · Double-click or F2 to edit"}
      </span>
      <span>Changes stay in this tab until reload</span>
    </footer>
  );
}

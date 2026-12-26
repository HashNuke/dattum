import { bindFormulaHighlights } from "@dattam/dom";
import { TracePane } from "./TracePane";
import type { TraceDirection } from "@dattam/core";
import { StepList } from "./Contents";
import { blankSteps, examplesByRoute } from "./routes";
import { useLayoutEffect, useRef, useState, useSyncExternalStore } from "react";
import { WorksheetGrid } from "@dattam/react";
import { sheetMenus } from "./sheet-menus";
import {
  createWorkspace,
  type Workspace,
  type WorkspaceDocument,
} from "./workspace";

/** The app owns the documents, so visiting another playground only unmounts the renderer. */
export function useWorkspace() {
  const [workspace, set] = useState<
    { store: Workspace } & ReturnType<Workspace["getSnapshot"]>
  >();
  useLayoutEffect(() => {
    const store = createWorkspace();
    const update = () => set({ store, ...store.getSnapshot() });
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
  document: doc,
  documents,
}: {
  store: Workspace;
  document: WorkspaceDocument;
  documents: readonly WorkspaceDocument[];
}) {
  const host = useRef<HTMLDivElement>(null);
  const lastField = useRef<HTMLTextAreaElement | null>(null);
  const guide = useRef<HTMLDialogElement>(null);
  const [menus, setMenus] = useState<ReturnType<typeof sheetMenus>>();
  const { presenter } = doc;
  const [trace, setTrace] = useState<{
    direction: TraceDirection;
    visit: number;
  }>();
  useLayoutEffect(() => {
    const controller = new AbortController();
    setMenus(
      sheetMenus(
        controller.signal,
        store,
        doc,
        documents,
        () => guide.current?.showModal(),
        (direction) =>
          setTrace((current) => ({
            direction,
            visit: (current?.visit ?? 0) + 1,
          })),
      ),
    );
    return () => controller.abort();
  }, [store, doc, documents]);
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
    if (trace)
      host.current
        ?.querySelector('td[tabindex="0"]')
        ?.scrollIntoView({ block: "nearest", inline: "nearest" });
  }, [trace]);
  return (
    <div className="workspace-body">
      <div
        className="workspace-sheet"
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
            rows={80}
            columns={26}
          />
        )}
        <SheetStatus document={doc} />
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
      {trace && (
        <TracePane
          presenter={presenter}
          key={trace.visit}
          initial={trace.direction}
          reveal={focusSelection}
          close={() => {
            setTrace(undefined);
            focusSelection();
          }}
        />
      )}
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

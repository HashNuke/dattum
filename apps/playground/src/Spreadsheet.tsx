import { useLayoutEffect, useState, useSyncExternalStore } from "react";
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

export function WorkbookPicker({
  workspace,
}: {
  workspace: NonNullable<ReturnType<typeof useWorkspace>>;
}) {
  return (
    <select
      aria-label="Workbook"
      className="workbook-picker"
      value={workspace.active.id}
      onChange={(e) => workspace.store.switchTo(Number(e.currentTarget.value))}
    >
      {workspace.documents.map((doc) => (
        <option key={doc.id} value={doc.id}>
          {doc.name}
        </option>
      ))}
    </select>
  );
}

export function Spreadsheet({
  store,
  document: doc,
}: {
  store: Workspace;
  document: WorkspaceDocument;
}) {
  const [menus, setMenus] = useState<ReturnType<typeof sheetMenus>>();
  const { presenter } = doc;
  useLayoutEffect(() => {
    const controller = new AbortController();
    setMenus(sheetMenus(controller.signal, store, doc));
    return () => controller.abort();
  }, [store, doc]);
  return (
    <div className="workspace-sheet">
      {menus && (
        <WorksheetGrid
          presenter={presenter}
          menus={menus}
          rows={80}
          columns={26}
        />
      )}
      <SheetStatus document={doc} />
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

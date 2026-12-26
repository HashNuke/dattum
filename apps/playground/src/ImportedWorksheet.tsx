import { WorksheetCopy } from "./WorksheetCopy";
import { bindWorksheetMenus } from "@dattam/dom";
import { useLayoutEffect, useRef, useState } from "react";
import { Downloads, WorkbookView } from "./WorkbookPanel";
import { fileMenu, focusWorkbook } from "./worksheet-files";
import type {
  ImportedDocument,
  Workspace,
  WorkspaceDocument,
} from "./workspace";

/** Imported files use the windowed view and typed scalar edits. Its menus
 * deliberately have no authored calculation or fresh export commands. */
export function ImportedWorksheet({
  store,
  document: doc,
  documents,
  pick,
}: {
  store: Workspace;
  document: ImportedDocument;
  documents: readonly WorkspaceDocument[];
  pick: () => void;
}) {
  const host = useRef<HTMLDivElement>(null);
  const menus = useRef<HTMLDivElement>(null);
  const [copy, setCopy] = useState(0);
  const [details, showDetails] = useState(false);
  const { session, presenter } = doc;
  useLayoutEffect(
    () => (details || copy ? store.holdActivation(doc) : undefined),
    [details, copy, store, doc],
  );
  useLayoutEffect(() => {
    const file = fileMenu(store, doc, documents, pick, {
      id: "sheet:report",
      label: "Import details and downloads",
      run: () => showDetails(true),
    });
    const edit = {
      label: "Edit",
      items: ["undo", "redo", null, "copy", "copyCsv", "sheet:copyOptions"],
    };
    return bindWorksheetMenus(
      menus.current!,
      host.current!.querySelector("table")!,
      presenter,
      {
        bar: [file.group, edit],
        commands: [
          ...file.commands,
          {
            id: "sheet:copyOptions",
            label: "Copy options",
            run: () => setCopy((current) => current + 1),
          },
        ],
        context: edit.items,
      },
    );
  }, [store, doc, documents, pick, presenter]);
  useLayoutEffect(() => {
    // WorkbookView restores before this parent's menu is installed. A
    // temporarily taller viewport can clamp the final rows off screen.
    const viewport = host.current!.querySelector<HTMLElement>(".sheet-window")!;
    const saved = doc.session.scroll.get(doc.presenter.getSnapshot().sheetId);
    if (saved) [viewport.scrollLeft, viewport.scrollTop] = saved;
    focusWorkbook(host.current!, doc);
  }, [doc]);
  const issues = session.blocked.length + session.warnings.length;
  return (
    <div className="workspace-body">
      <div ref={host} className="workspace-import dattam-sheet">
        <div className="import-menu">
          <div ref={menus} />
          <strong title={doc.name}>{doc.name}</strong>
          <button onClick={() => showDetails(true)}>
            Review import{issues > 0 && " (" + issues + ")"}
          </button>
        </div>
        <WorkbookView
          session={session}
          inspector={false}
          reveal={copy}
          controls={
            <span className="import-info">
              Formulas are read-only. Saved results can be out of date.
            </span>
          }
        />
        {details && <ImportReport doc={doc} close={() => showDetails(false)} />}
      </div>
      {copy > 0 && (
        <WorksheetCopy
          key={copy}
          doc={doc}
          close={() => {
            setCopy(0);
            focusWorkbook(host.current!, doc);
          }}
        />
      )}
    </div>
  );
}

function ImportReport({
  doc,
  close,
}: {
  doc: ImportedDocument;
  close: () => void;
}) {
  const dialog = useRef<HTMLDialogElement>(null);
  useLayoutEffect(() => dialog.current!.showModal(), []);
  const { session } = doc;
  const issues = [...new Set([...session.blocked, ...session.warnings])];
  return (
    <dialog
      ref={dialog}
      aria-label="Import details"
      onClose={close}
      className="workspace-guide import-report"
    >
      <h1>{doc.name}</h1>
      <p>
        The original file stays unchanged. Edits live in this tab until you
        close the workbook or reload.
      </p>
      <p>
        Formulas and errors are read-only. Saved formula results may be stale,
        including after edits.
      </p>
      {session.blocked.length > 0 && (
        <strong>Cannot make a data-only copy of this workbook.</strong>
      )}
      {issues.length > 0 && (
        <ul>
          {issues.map((message) => (
            <li key={message}>{message}</li>
          ))}
        </ul>
      )}
      <Downloads session={session} />
      <form method="dialog">
        <button>Close</button>
      </form>
    </dialog>
  );
}

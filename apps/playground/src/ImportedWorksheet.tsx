import { ChangesPane, useChangeMarkers } from "./ChangesPane";
import { WorksheetCopy } from "./WorksheetCopy";
import { bindWorksheetMenus, type SheetStripOptions } from "@dattum/dom";
import { SheetStrip } from "@dattum/react";
import { useLayoutEffect, useMemo, useRef, useState } from "react";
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
  const [tool, setTool] = useState<{
    kind: "copy" | "changes";
    visit: number;
  }>();
  const [jump, setJump] = useState(0);
  useChangeMarkers(host, doc.changes);
  function closeTool() {
    setTool(undefined);
    focusWorkbook(host.current!, doc);
  }
  const [details, showDetails] = useState(false);
  const { session, presenter } = doc;
  useLayoutEffect(
    () =>
      details || tool?.kind === "copy" ? store.holdActivation(doc) : undefined,
    [details, tool, store, doc],
  );
  useLayoutEffect(() => {
    const file = fileMenu(store, doc, documents, pick, {
      id: "sheet:report",
      label: "Import details and downloads",
      run: () => showDetails(true),
    });
    function open(kind: "copy" | "changes") {
      setTool((previous) => ({ kind, visit: (previous?.visit ?? 0) + 1 }));
    }
    const edit = {
      label: "Edit",
      items: [
        "undo",
        "redo",
        null,
        "copy",
        "copyCsv",
        "sheet:copyOptions",
        "sheet:changes",
      ],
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
            run: () => open("copy"),
          },
          {
            id: "sheet:changes",
            label: "Review changes",
            run: () => open("changes"),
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
  const strip = useMemo<SheetStripOptions>(
    () => ({
      unavailable: "Sheet structure is read-only for imported files",
      hold: () => store.holdActivation(doc),
      beforeSwitch(id) {
        // A scroll event may arrive after the activation and name the wrong
        // sheet. Capture the outgoing offset before the virtual grid changes.
        const viewport =
          host.current!.querySelector<HTMLElement>(".sheet-window")!;
        session.scroll.set(id, [viewport.scrollLeft, viewport.scrollTop]);
      },
      onActivate() {
        host.current
          ?.querySelector<HTMLElement>(".sheet-window")
          ?.focus({ preventScroll: true });
      },
    }),
    [session, store, doc],
  );
  const issues = session.blocked.length + session.warnings.length;
  return (
    <div className="workspace-body">
      <div ref={host} className="workspace-import dattum-sheet">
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
          addressOptions={strip}
          reveal={tool?.visit}
          jump={jump}
          controls={
            <span className="import-info">
              Sheet structure is read-only. Formulas are read-only. Saved
              results can be out of date.
            </span>
          }
        />
        <footer>
          <SheetStrip presenter={presenter} options={strip} />
        </footer>
        {details && (
          <ImportReport
            doc={doc}
            close={() => showDetails(false)}
            locate={() => {
              showDetails(false);
              setJump((value) => value + 1);
            }}
          />
        )}
      </div>
      {tool &&
        (tool.kind === "changes" ? (
          <ChangesPane
            key={tool.visit}
            doc={doc}
            store={store}
            close={closeTool}
            reveal={() => setJump((value) => value + 1)}
          />
        ) : (
          <WorksheetCopy key={tool.visit} doc={doc} close={closeTool} />
        ))}
    </div>
  );
}

function ImportReport({
  doc,
  close,
  locate,
}: {
  doc: ImportedDocument;
  close: () => void;
  locate: () => void;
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
        The original excludes your edits. Only supported changes can be
        downloaded. Edits stay in this tab until you close it or reload.
      </p>
      <p>
        Sheet structure is read-only. Formulas and errors are read-only, and
        saved results can be out of date.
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
      <Downloads
        session={session}
        onLocate={() => {
          // Release the modal focus trap before the virtual grid focuses the cell.
          dialog.current?.close();
          locate();
        }}
      />
      <form method="dialog">
        <button>Close</button>
      </form>
    </dialog>
  );
}

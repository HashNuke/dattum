import { ChangesPane, useChangeMarkers } from "./ChangesPane";
import { FileSearch } from "lucide-react";
import type { SheetVisibilityCommands } from "@dattum/core";
import { WorksheetNotice, type Notice } from "./WorksheetNotice";
import { useSheetVisibility } from "./visibility-controls";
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
  const [notice, setNotice] = useState<Notice>();
  const [menuDocuments, setMenuDocuments] = useState(documents);
  const { commands: visibility, choosing } = useSheetVisibility(
    presenter,
    session.visibility,
    {
      blocked: () =>
        !host.current || !!tool || store.getSnapshot().active !== doc,
      hold: () => store.holdActivation(doc),
      notify(message) {
        const { revision, sheetId } = presenter.getSnapshot();
        setNotice({ message, revision, sheetId, occurrence: revision });
      },
    },
  );
  // A second local file may finish opening while the user is still choosing
  // a tab here. Defer replacing the File menu and its command controller.
  useLayoutEffect(() => {
    if (!choosing) setMenuDocuments(documents);
  }, [choosing, documents]);
  const structure = visibility
    ? "Show hidden sheets in this session."
    : "Sheet structure is read-only.";
  useLayoutEffect(
    () =>
      details || tool?.kind === "copy" ? store.holdActivation(doc) : undefined,
    [details, tool, store, doc],
  );
  useLayoutEffect(() => {
    const file = fileMenu(store, doc, menuDocuments, pick, {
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
        bar: [
          file.group,
          edit,
          ...(visibility
            ? [{ label: "View", items: [visibility.show.id] }]
            : []),
        ],
        commands: [
          ...file.commands,
          ...(visibility ? [visibility.show] : []),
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
  }, [store, doc, menuDocuments, pick, presenter, visibility]);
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
      visibility: tool ? undefined : visibility,
      unavailable: visibility
        ? "New sheets cannot be added to imported files"
        : "Sheet structure is read-only for imported files",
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
    [session, store, doc, visibility, tool],
  );
  const issues = session.blocked.length + session.warnings.length;
  const reportLabel = issues ? `Review import (${issues})` : "Review import";
  return (
    <div className="workspace-body">
      <div ref={host} className="workspace-import dattum-sheet">
        <div className="import-menu">
          <div ref={menus} />
          <strong title={doc.name}>{doc.name}</strong>
          <button
            aria-label={reportLabel}
            title={reportLabel}
            onClick={() => showDetails(true)}
          >
            <span>{reportLabel}</span>
            <FileSearch aria-hidden="true" size={18} />
            {issues > 0 && (
              <small aria-hidden="true">{issues > 99 ? "99+" : issues}</small>
            )}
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
              {structure} Formulas are read-only. Saved results can be out of
              date.
            </span>
          }
        />
        {notice && (
          <WorksheetNotice
            notice={notice}
            presenter={presenter}
            dismiss={(restore) => {
              setNotice((current) =>
                current === notice ? undefined : current,
              );
              if (restore) focusWorkbook(host.current!, doc);
            }}
          />
        )}
        <footer>
          <SheetStrip presenter={presenter} options={strip} />
        </footer>
        {details && (
          <ImportReport
            doc={doc}
            visibility={tool ? undefined : visibility}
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
  visibility,
  close,
  locate,
}: {
  doc: ImportedDocument;
  visibility?: SheetVisibilityCommands;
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
        {visibility
          ? "Use Hidden sheets to show a worksheet in this session."
          : "Sheet structure is read-only."}{" "}
        Formulas and errors are read-only, and saved results can be out of date.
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
        visibility={visibility}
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

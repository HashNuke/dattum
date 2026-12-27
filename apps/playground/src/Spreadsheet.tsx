import { ConditionsPane } from "./ConditionsPane";
import { ChangesPane, useChangeMarkers } from "./ChangesPane";
import { WorksheetCopy, ClipboardNotice } from "./WorksheetCopy";
import { GoToCell } from "./GoToCell";
import { focusWorkbook } from "./worksheet-files";
import { ImportedWorksheet } from "./ImportedWorksheet";
import "./worksheet-files.css";
import "@dattum/dom/sheets.css";
import {
  createFeedback,
  sheetCommand,
  type ConfirmationRequest,
  type Feedback,
} from "@dattum/core";
import { DownloadEffects } from "./DownloadEffects";
import type { SheetDecision } from "./sheet-download";
import { ConfirmationDialog } from "./ConfirmationDialog";
import { WorksheetNotice, type Notice, MergeEffects } from "./WorksheetNotice";
import { DeletionEffects } from "./DeletionEffects";
import { PivotPane } from "./PivotPane";
import { TablePane } from "./TablePane";
import {
  type SheetStripOptions,
  bindFormulaBar,
  bindNameBox,
  bindFormulaHighlights,
  bindWorksheetView,
  createWorksheetToolbar,
} from "@dattum/dom";
import { TracePane } from "./TracePane";
import { ListPane, WorksheetList, type ListSession } from "./WorksheetList";
import { WorkbookExercise } from "./WorkbookExercise";
import { StepList } from "./Contents";
import { blankSteps, examplesByRoute } from "./routes";
import {
  useCallback,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
  useSyncExternalStore,
} from "react";
import { WorksheetGrid, SheetStrip } from "@dattum/react";
import { sheetMenus, type WorksheetTool } from "./sheet-menus";
import { useSheetVisibility } from "./visibility-controls";
import {
  createWorkspace,
  type AuthoredDocument,
  type FileNotice,
  type Workspace,
  type WorkspaceDocument,
} from "./workspace";

// Install the optional controls after the native field and highlight layer.
// The document and draft survive toggles and changes to the menu.
function workspaceView(hold: () => () => void): typeof bindWorksheetView {
  return (root, presenter) => {
    const release = bindWorksheetView(root, presenter);
    const field = root.querySelector<HTMLTextAreaElement>(
      ".dattum-value-bar textarea",
    )!;
    const bar = bindFormulaBar(field);
    const nameBox = bindNameBox(
      root.querySelector<HTMLElement>(".dattum-value-bar strong")!,
      presenter,
      { hold },
    );
    const stop = presenter.subscribe(bar.refresh);
    return () => {
      stop();
      nameBox.dispose();
      bar.dispose();
      release();
    };
  };
}

/** The app owns the documents, so visiting another playground only unmounts the renderer. */
export function useWorkspace(visible: boolean) {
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
  const store = workspace?.store;
  const active = workspace?.active;
  useLayoutEffect(() => {
    // A background reader can finish while an example is on screen.
    // Keep the user's book active until they choose the new one.
    if (!visible && store && active) return store.holdActivation(active);
  }, [visible, store, active]);
  return workspace;
}

/** Keep the same native picker between workbooks. Open synchronously from
 * the File action so the browser still recognizes the user gesture. */
export function Spreadsheet({
  store,
  toolbar,
  document: doc,
  documents,
  notice,
}: {
  store: Workspace;
  toolbar: ReturnType<typeof createWorksheetToolbar>;
  document: WorkspaceDocument;
  documents: readonly WorkspaceDocument[];
  notice?: FileNotice;
}) {
  const picker = useRef<HTMLInputElement>(null);
  const pick = useCallback(() => picker.current?.click(), []);
  return (
    <>
      <input
        ref={picker}
        hidden
        type="file"
        accept=".xlsx"
        onChange={(event) => {
          const file = event.target.files?.[0];
          event.target.value = "";
          if (file && event.currentTarget.isConnected)
            void store.openXlsx(file);
        }}
      />
      <ClipboardNotice
        resume={() => focusWorkbook(picker.current!.parentElement!, doc)}
      />
      {notice && (
        <div className="worksheet-notice">
          <span role={notice.kind === "error" ? "alert" : "status"}>
            {notice.message}
          </span>
          {notice.kind === "ready" && (
            <button
              disabled={notice.held}
              onClick={() => store.switchTo(notice.id)}
            >
              Switch workbook
            </button>
          )}
          {notice.kind === "busy" ? (
            <button onClick={store.cancelOpen}>Cancel import</button>
          ) : (
            <button
              onClick={() => {
                store.dismissNotice();
                focusWorkbook(picker.current!.parentElement!, doc);
              }}
            >
              Dismiss
            </button>
          )}
        </div>
      )}
      {doc.origin === "imported" ? (
        <ImportedWorksheet
          key={doc.id}
          document={doc}
          store={store}
          documents={documents}
          pick={pick}
        />
      ) : (
        <AuthoredWorksheet
          key={doc.id}
          document={doc}
          store={store}
          documents={documents}
          pick={pick}
          toolbar={toolbar}
        />
      )}
    </>
  );
}

function AuthoredWorksheet({
  pick,
  store,
  toolbar,
  document: doc,
  documents,
}: {
  pick: () => void;
  store: Workspace;
  toolbar: ReturnType<typeof createWorksheetToolbar>;
  document: AuthoredDocument;
  documents: readonly WorkspaceDocument[];
}) {
  const host = useRef<HTMLDivElement>(null);
  const bindView = useMemo(
    () => workspaceView(() => store.holdActivation(doc)),
    [store, doc],
  );
  const lastField = useRef<HTMLTextAreaElement | null>(null);
  const guide = useRef<HTMLDialogElement>(null);
  const [jumping, setJumping] = useState(false);
  const [exercise, setExercise] = useState<{ index: number; visit: number }>();
  const [guiding, setGuiding] = useState(false);
  const [decision, setDecision] =
    useState<ConfirmationRequest<SheetDecision>>();
  const [notice, setNotice] = useState<Notice>();
  const [menuDocuments, setMenuDocuments] = useState(documents);
  const [menus, setMenus] = useState<ReturnType<typeof sheetMenus>>();
  const { presenter } = doc;
  const [list, setList] = useState<ListSession>();
  const [tool, setTool] = useState<{
    kind: WorksheetTool;
    visit: number;
  }>();
  useChangeMarkers(host, doc.changes);
  const held = !!(
    (tool && tool.kind !== "changes") ||
    list ||
    decision ||
    guiding ||
    jumping
  );
  useLayoutEffect(
    () => (held ? store.holdActivation(doc) : undefined),
    [store, doc, held],
  );
  // Keep menu closures stable. Commands must check current tool ownership
  // even when a host invokes a previously captured menu action.
  const blocked = held || !!tool;
  const guard = useRef(false);
  useLayoutEffect(() => {
    if (!blocked) return;
    guard.current = true;
    // Release during cleanup, before the next strip reads availability in
    // its child layout effect. A subsequent cell selection is unnecessary.
    return () => {
      guard.current = false;
    };
  }, [blocked]);
  const addSheet = useMemo(
    () =>
      sheetCommand(
        doc.sheets,
        presenter,
        () =>
          !host.current || guard.current || store.getSnapshot().active !== doc,
      ),
    [doc, presenter, store],
  );
  // Keep the command owner alive for this whole document view. Opening a
  // second file can change the menu while a decision is still outstanding.
  const lifetime = useRef<{
    signal: AbortSignal;
    feedback: Feedback<SheetDecision>;
  } | null>(null);
  useLayoutEffect(() => {
    const controller = new AbortController();
    const { signal } = controller;
    let occurrence = 0;
    const feedback = createFeedback<SheetDecision>({
      signal,
      notify(message) {
        const snapshot = doc.presenter.getSnapshot();
        const { revision, sheetId } = snapshot;
        setNotice({
          occurrence: ++occurrence,
          message,
          revision,
          sheetId,
          failedAt: message.severity === "info" ? undefined : snapshot,
        });
      },
      present(request) {
        setNotice(undefined);
        setDecision(request);
      },
      dismiss: (request) => {
        // Consume the reply before releasing deferred File menu changes.
        // Never let an old request dismiss a new question.
        setTimeout(() => {
          if (!signal.aborted)
            setDecision((current) =>
              current === request ? undefined : current,
            );
        }, 0);
      },
    });
    lifetime.current = { signal, feedback };
    return () => controller.abort();
  }, [doc]);
  const { commands: visibility, choosing } = useSheetVisibility(
    presenter,
    doc.visibility,
    {
      hold: () => store.holdActivation(doc),
      blocked: () =>
        !host.current || guard.current || store.getSnapshot().active !== doc,
      notify: (message) => lifetime.current?.feedback.notify(message),
    },
  );
  useLayoutEffect(() => {
    if (!decision && !choosing) setMenuDocuments(documents);
  }, [documents, decision, choosing]);
  useLayoutEffect(() => {
    const { signal, feedback } = lifetime.current!;
    setMenus(
      sheetMenus(
        signal,
        toolbar,
        store,
        doc,
        menuDocuments,
        pick,
        feedback,
        addSheet,
        () => {
          setGuiding(true);
          guide.current?.showModal();
        },
        () => setJumping(true),
        (kind) =>
          setTool((current) => ({
            kind,
            visit: (current?.visit ?? 0) + 1,
          })),
        visibility,
      ),
    );
  }, [store, doc, menuDocuments, toolbar, pick, addSheet, visibility]);
  const mounted = !!menus;
  // File navigation mounts a new surface after the previous menu closes.
  // Resume the shared draft or active coordinate instead of losing keyboard focus.
  useLayoutEffect(() => {
    if (!mounted) return;
    const editing = presenter.getSnapshot().mode === "edit";
    const field = host.current?.querySelector<HTMLElement>(
      editing ? ".dattum-value-bar textarea" : 'td[tabindex="0"]',
    );
    field?.focus();
    if (field instanceof HTMLTextAreaElement)
      field.setSelectionRange(field.value.length, field.value.length);
  }, [mounted, presenter]);
  const focusSelection = useCallback(() => {
    const hostNode = host.current;
    if (!hostNode) return;
    const field =
      presenter.getSnapshot().mode === "edit" && lastField.current?.isConnected
        ? lastField.current
        : hostNode.querySelector<HTMLElement>('td[tabindex="0"]');
    field?.focus({ preventScroll: true });
    field?.scrollIntoView({ block: "nearest", inline: "nearest" });
  }, [presenter]);
  const resumeDownload = useCallback(() => {
    const root = host.current;
    if (
      root?.isConnected &&
      !doc.presenter.isDisposed() &&
      store.getSnapshot().active === doc &&
      !root.querySelector("dialog[open]")
    )
      focusWorkbook(root, doc);
  }, [doc, store]);
  const strip = useMemo<SheetStripOptions>(
    () => ({
      add: blocked ? undefined : addSheet,
      visibility: blocked ? undefined : visibility,
      hold: () => store.holdActivation(doc),
      onActivate: focusSelection,
      onError(error) {
        lifetime.current?.feedback.notify({
          severity: "error",
          summary:
            error instanceof Error ? error.message : "Sheet operation failed.",
        });
      },
    }),
    [blocked, addSheet, doc, store, focusSelection, visibility],
  );
  useLayoutEffect(() => {
    // Narrowing the viewport to make room for a tool can hide the selection.
    // If the whole workspace needs scrolling, keep the newly focused pane
    // on screen instead of pulling the page back to the grid.
    const workspace = host.current?.parentElement;
    if (
      (tool || exercise?.visit) &&
      workspace &&
      workspace.clientHeight <= window.innerHeight
    )
      host.current
        ?.querySelector('td[tabindex="0"]')
        ?.scrollIntoView({ block: "nearest", inline: "nearest" });
  }, [tool, exercise?.visit]);
  const returning = useRef(false);
  useLayoutEffect(() => {
    if (list) return () => list.view.dispose();
    if (returning.current) {
      returning.current = false;
      focusSelection();
    }
  }, [list, tool]);
  function closeTool() {
    setTool(undefined);
    if (exercise !== undefined) returning.current = true;
    else focusSelection();
  }
  return (
    <div className="workspace-body">
      <div
        className="workspace-sheet dattum-compact"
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
            view={bindView}
            rows={80}
            columns={26}
          />
        )}
        {notice && (
          <WorksheetNotice
            notice={notice}
            presenter={presenter}
            dismiss={(restore) => {
              setNotice((current) =>
                current === notice ? undefined : current,
              );
              if (restore) focusSelection();
            }}
          />
        )}
        <SheetStatus document={doc} options={strip} />
        {jumping && (
          <GoToCell
            presenter={presenter}
            close={() => {
              setJumping(false);
              focusSelection();
            }}
          />
        )}
        {decision && (
          <ConfirmationDialog
            request={decision}
            onWithdraw={
              "openingSheet" in decision.detail ? resumeDownload : undefined
            }
            region={
              "openingSheet" in decision.detail
                ? "Download details"
                : "axis" in decision.detail
                  ? "Effects of deletion"
                  : "Effects of merge"
            }
          >
            {"openingSheet" in decision.detail ? (
              <DownloadEffects
                summary={decision.detail}
                message={decision.message}
              />
            ) : "axis" in decision.detail ? (
              <DeletionEffects summary={decision.detail} />
            ) : (
              <MergeEffects
                summary={decision.detail}
                message={decision.message}
              />
            )}
          </ConfirmationDialog>
        )}
        <dialog
          ref={guide}
          onClose={() => setGuiding(false)}
          aria-label="Spreadsheet steps"
          className="workspace-guide"
        >
          <StepList
            example={doc.id === 0 ? examplesByRoute.workspace : blankSteps}
          />
          <form method="dialog" className="exercise-actions">
            <button type="submit">Hide steps</button>
            <button
              type="button"
              onClick={() => {
                guide.current?.close();
                setTool(undefined);
                setExercise((previous) => ({
                  index: 0,
                  visit: (previous?.visit ?? 0) + 1,
                }));
              }}
            >
              Start exercise
            </button>
          </form>
        </dialog>
      </div>
      {exercise !== undefined && !tool && !list && (
        <WorkbookExercise
          sales={doc.id === 0}
          key={exercise.visit}
          index={exercise.index}
          move={(index) => setExercise({ ...exercise, index })}
          close={() => {
            setExercise(undefined);
            focusSelection();
          }}
        />
      )}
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
        (tool.kind === "conditions" ? (
          <ConditionsPane
            key={tool.visit}
            presenter={presenter}
            close={closeTool}
            reveal={focusSelection}
          />
        ) : tool.kind === "changes" ? (
          <ChangesPane
            key={tool.visit}
            doc={doc}
            store={store}
            reveal={focusSelection}
            close={closeTool}
          />
        ) : tool.kind === "copy" ? (
          <WorksheetCopy key={tool.visit} doc={doc} close={closeTool} />
        ) : tool.kind === "list" ? (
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

function SheetStatus({
  document: doc,
  options,
}: {
  document: AuthoredDocument;
  options: SheetStripOptions;
}) {
  const { presenter } = doc;
  const state = useSyncExternalStore(
    presenter.subscribe,
    presenter.getSnapshot,
  );
  return (
    <footer>
      <SheetStrip presenter={presenter} options={options} />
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

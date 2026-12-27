import { useLayoutEffect, useRef, useSyncExternalStore } from "react";
import type {
  FeedbackMessage,
  MergeSummary,
  WorkbookPresenter,
} from "@dattum/core";
import { CircleAlert, TriangleAlert, X } from "lucide-react";
import "./worksheet-notice.css";

/** Keep an action tied to the exact edit it describes, even if the user
 * changes sheets or makes another edit before React paints the notice. */
export type Notice = Readonly<{
  /** A repeat of the same message still needs a fresh live-region update. */
  occurrence: number;
  message: FeedbackMessage;
  sheetId: string;
  revision: number;
  /** A rejected command belongs to its original selection and mode. */
  failedAt?: ReturnType<WorkbookPresenter["getSnapshot"]>;
}>;

export function WorksheetNotice({
  notice,
  presenter,
  dismiss,
}: {
  notice: Notice;
  presenter: WorkbookPresenter;
  dismiss: (restore: boolean) => void;
}) {
  const snapshot = useSyncExternalStore(
    presenter.subscribe,
    presenter.getSnapshot,
  );
  const { message } = notice;
  const current = (state: typeof snapshot) =>
    state.revision === notice.revision &&
    state.sheetId === notice.sheetId &&
    (!notice.failedAt || notice.failedAt === state);
  const undoable = (state: typeof snapshot) =>
    current(state) &&
    state.revision === message.undoRevision &&
    state.canUndo &&
    state.mode === "navigate";
  const stale = !current(snapshot);
  useLayoutEffect(() => {
    if (stale) dismiss(false);
  }, [stale, dismiss]);
  const region = useRef<HTMLDivElement>(null);
  useLayoutEffect(() => {
    // An expanded formula bar can push the notice below a short screen.
    // Reveal only a fresh correction and leave keyboard focus in the grid.
    if (notice.message.severity !== "info")
      region.current?.scrollIntoView?.({ block: "nearest", inline: "nearest" });
  }, [notice]);
  if (stale) return null;
  return (
    <div
      ref={region}
      className="worksheet-notice"
      data-severity={message.severity}
    >
      {message.severity === "warning" && (
        <TriangleAlert size={18} role="img" aria-label="Warning" />
      )}
      {message.severity === "error" && (
        <CircleAlert size={18} role="img" aria-label="Error" />
      )}
      <span
        role={message.severity === "error" ? "alert" : "status"}
        aria-atomic="true"
      >
        <span key={notice.occurrence}>
          {message.summary}
          {message.detail && " " + message.detail}
        </span>
      </span>
      {undoable(snapshot) && (
        <button
          type="button"
          aria-label={message.undoLabel ?? "Undo last change"}
          onClick={() => {
            if (undoable(presenter.getSnapshot())) presenter.undo();
            dismiss(true);
          }}
        >
          Undo
        </button>
      )}
      <button
        type="button"
        aria-label="Dismiss notification"
        onMouseDown={(event) => event.preventDefault()}
        onClick={() => dismiss(true)}
      >
        <X size={18} aria-hidden="true" />
      </button>
    </div>
  );
}

/** Disclose effects without displaying or copying potentially sensitive values. */
export function MergeEffects({
  summary: s,
  message,
}: {
  summary: MergeSummary;
  message: string;
}) {
  return (
    <>
      <p>
        {message}
        {s.removedFormulas > 0 && (
          <>
            {" "}
            This includes{" "}
            <strong>
              {s.removedFormulas.toLocaleString("en-US")}{" "}
              {s.removedFormulas === 1 ? "formula" : "formulas"}
            </strong>
            .
          </>
        )}
      </p>
      <p>
        {s.ownerFormula
          ? "The formula in " + s.owner + " stays, but its result may change. "
          : ""}
        Formulas that use these cells may recalculate.
      </p>
      <p>
        You can undo this merge.
        {s.mayExpireUndo ? " Older undo steps may expire." : ""}
        {s.clearsRedo ? " This clears redo." : ""}
      </p>
    </>
  );
}

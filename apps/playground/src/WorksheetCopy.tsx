import { useSyncExternalStore } from "react";
import { clipboardJob, selectionLabel } from "./clipboard-job";
import { CopyPanel } from "./CopyPanel";
import { WorksheetPane } from "./WorksheetPane";
import type { WorkspaceDocument } from "./workspace";

/** The active pane can disappear before the browser finishes a write.
 * Report late results against the submitted document, never the active one. */
export function ClipboardNotice({ resume }: { resume: () => void }) {
  const job = useSyncExternalStore(clipboardJob.watch, clipboardJob.read);
  if (!job?.label) return null;
  const pending = job.status === "pending";
  return (
    <div className="worksheet-notice clipboard-notice">
      <span role="status">
        {pending
          ? "Copying "
          : job.status === "copied"
            ? "Copied "
            : "Could not copy "}
        {job.label}.
        {pending &&
          " This write may finish after a later copy. Preview and manual copy remain available."}
      </span>
      {!pending && (
        <button
          onClick={() => {
            clipboardJob.dismiss();
            resume();
          }}
        >
          Dismiss copy result
        </button>
      )}
    </div>
  );
}

export function WorksheetCopy({
  doc,
  close,
}: {
  doc: WorkspaceDocument;
  close: () => void;
}) {
  const { presenter } = doc;
  const state = useSyncExternalStore(
    presenter.subscribe,
    presenter.getSnapshot,
  );
  return (
    <WorksheetPane title="Copy options" focusControl close={close}>
      <CopyPanel
        view={presenter}
        source={doc.origin === "authored"}
        docked={{
          label: selectionLabel(doc),
          disabled: state.mode !== "navigate",
        }}
      />
    </WorksheetPane>
  );
}

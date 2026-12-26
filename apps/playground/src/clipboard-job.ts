import { address } from "@dattam/core";
import type { WorkspaceDocument } from "./workspace";

/** The permission prompt can outlive the source view. Retain a label only,
 * never the document or any clipboard text, after submission. */
type Job = Readonly<{
  label?: string;
  status: "pending" | "copied" | "failed";
}>;
let state: Job | undefined;
const listeners = new Set<() => void>();
function publish(next?: Job) {
  state = next;
  for (const notify of [...listeners]) {
    try {
      notify();
    } catch {
      // A detached or failed observer cannot veto a write, strand its
      // completion handle or silence other subscribers.
    }
  }
}
export const clipboardJob = {
  watch(notify: () => void) {
    listeners.add(notify);
    return () => {
      listeners.delete(notify);
    };
  },
  read: () => state,
  begin(label?: string) {
    if (state?.status === "pending")
      throw Error("A clipboard write is pending.");
    const job = { label, status: "pending" } as const;
    publish(job);
    return (copied: boolean) => {
      if (state === job)
        publish(
          label ? { label, status: copied ? "copied" : "failed" } : undefined,
        );
    };
  },
  dismiss() {
    if (state && state.status !== "pending") publish();
  },
};

/** Capture the committed selection before asking for clipboard permission. */
export function selectionLabel(doc: WorkspaceDocument) {
  const { book, sheetId, range } = doc.presenter.getSnapshot();
  const sheet = book.sheets.find((s) => s.id === sheetId)!;
  const start = address(range);
  const end = address({
    row: range.row + range.rows - 1,
    column: range.column + range.columns - 1,
  });
  return [doc.name, sheet.name, start === end ? start : start + ":" + end].join(
    " · ",
  );
}

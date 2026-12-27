import {
  useLayoutEffect,
  useId,
  useMemo,
  useRef,
  useSyncExternalStore,
} from "react";
import { address, sheetLabels } from "@dattum/core";
import type {
  XlsxTextIssue,
  XlsxPreservationReason,
  XlsxPreservedCopy,
} from "@dattum/xlsx/preserve";
import type { ImportedSession } from "./local-xlsx";
import { createCopyReview, type CopyReview } from "./preserved-copy";
import { save } from "./save";

const reason = {
  edit: "This copy can update existing numbers, booleans and plain text. Undo other changes and try again.",
  package: "This file has parts or formatting Dattum can’t preserve.",
  workbook: "Dattum can’t preserve this workbook’s settings.",
  worksheet: "Dattum can’t preserve all features on these sheets.",
  formula: "Dattum can’t preserve one or more formulas in this file.",
  xml: "Dattum can’t safely edit this file’s XML.",
  verification:
    "The edited file didn’t pass the final check. No copy was saved.",
} satisfies Record<XlsxPreservationReason, string>;

const correction = {
  edgeSpace: "starts or ends with whitespace. Remove it and check again.",
  character: "contains an unsupported character. Remove it or undo the edit.",
  length: "exceeds 32,767 UTF-16 code units. Shorten the text and check again.",
  type: "must stay a text cell. Undo the type change and check again.",
  empty: "needs text. Enter a label or undo the edit.",
} satisfies Record<XlsxTextIssue["kind"], string>;

function quantity(n: number, label: string) {
  return n + " " + label + (n === 1 ? "" : "s");
}
/** A label can move in the file even when its value in the grid stays put. */
function sharedLabelDetail({
  tableChanged,
  entries,
  originalEntries,
  reindexedCells,
}: NonNullable<XlsxPreservedCopy["sharedStrings"]>) {
  const direction = entries > originalEntries ? "increased" : "decreased";
  const labels = !tableChanged
    ? "Reused existing labels."
    : originalEntries === entries
      ? "Updated the shared labels."
      : `Shared labels ${direction} from ${originalEntries} to ${entries}.`;
  const references = reindexedCells
    ? "Updated " + quantity(reindexedCells, "label reference") + "."
    : "No label references moved.";
  return labels + " " + references;
}

function Summary({ copy }: { copy: Omit<XlsxPreservedCopy, "bytes"> }) {
  const retained = copy.sourceLocation
    ? copy.documentIds
      ? "file location and document IDs"
      : "file location"
    : copy.documentIds
      ? "document IDs"
      : "";
  return (
    <>
      <strong>
        {copy.dialect === "strict" ? "Strict" : "Transitional"} ·{" "}
        {quantity(copy.changedCells, "cell")} changed on{" "}
        {quantity(copy.editedSheets, "sheet")}
      </strong>
      {copy.retainedSheetDimensions !== undefined &&
        copy.retainedSheetDimensions > 0 && (
          <p>
            {quantity(copy.retainedSheetDimensions, "saved worksheet range")}{" "}
            kept.
          </p>
        )}
      {copy.sharedStrings && <p>{sharedLabelDetail(copy.sharedStrings)}</p>}
      <p>
        {quantity(copy.changedParts, "part")} updated. {copy.retainedParts} kept
        byte for byte. Repacked as ZIP32.
      </p>
      {copy.recalculation && (
        <p>
          {copy.removedCaches > 0 &&
            quantity(copy.removedCaches, "saved formula result") + " removed. "}
          Open the file in a spreadsheet app to recalculate. Other viewers may
          show blanks.
        </p>
      )}
      <p>
        {retained
          ? "This copy keeps the original " + retained + "."
          : "This copy keeps content from the original file."}{" "}
        Check for private information before sharing.
      </p>
    </>
  );
}

function Notice({
  state,
  dataOnly,
  location,
}: {
  state: CopyReview;
  dataOnly: boolean;
  location: string;
}) {
  switch (state.status) {
    case "idle":
      return null;
    case "checking":
      return "Checking workbook and edits…";
    case "draft":
      return "Finish the current edit before checking a copy.";
    case "ready":
      return <Summary copy={state.copy} />;
    case "unchanged":
      return "No changes to save. You can download the original.";
    case "downloaded":
      return "Download started. The original file is unchanged.";
    case "stale":
      return "This review expired. Check your edits again before downloading.";
    case "failed":
      return state.stage === "download"
        ? "The download couldn’t start. Check the copy again to retry."
        : "The check couldn’t finish. Try again or keep the original.";
    case "refused":
      if (state.textIssue)
        return location + " " + correction[state.textIssue.kind];
      return (
        <>
          {reason[state.reason]}{" "}
          {dataOnly
            ? "Keep the original or review a data-only copy."
            : "You can still download the original."}
        </>
      );
  }
}

/** Share the same review and explicit confirmation in the workbook inspector
 * and the spreadsheet's import dialog. Keep focus on the initiating control
 * while a check runs so background completion never steals focus. */
export function EditedCopy({
  session,
  onLocate,
}: {
  session: ImportedSession;
  onLocate?: () => void;
}) {
  const review = useMemo(() => createCopyReview(session), [session]);
  const state = useSyncExternalStore(
    review.subscribe,
    review.getSnapshot,
    review.getSnapshot,
  );
  const control = useRef<HTMLButtonElement>(null);
  useLayoutEffect(() => {
    // When the worker finishes, its report grows above the remaining
    // controls. Keep the user's current choice visible without moving focus
    // back from another control, the sheet or another document.
    if (state.status === "checking" || state.status === "idle") return;
    const trigger = control.current;
    const active = trigger?.ownerDocument.activeElement;
    const panel = trigger?.closest("dialog") ?? trigger?.closest(".downloads");
    if (!active || !panel?.contains(active)) return;
    const group = trigger?.parentElement;
    const height = panel.ownerDocument.defaultView?.innerHeight ?? 0;
    const room = Math.min(height, panel.clientHeight);
    const target =
      active === trigger && group && group.clientHeight <= room
        ? group
        : active;
    target.scrollIntoView?.({ block: "nearest", inline: "nearest" });
  }, [state]);
  const status = useId();
  const issue = state.status === "refused" ? state.textIssue : undefined;
  const location = issue
    ? (session.workbook.sheets.length > 1
        ? "Sheet " + (issue.sheetIndex + 1) + ", "
        : "") + address(issue)
    : "";
  const ready = state.status === "ready",
    checking = state.status === "checking";
  // This kind of copy keeps the source view even if the host visits
  // another worksheet before approving the download.
  const { sheets } = session.workbook;
  const opening =
    ready &&
    (session.activeSheetId === undefined
      ? sheets[0]
      : sheets.find((s) => s.id === session.activeSheetId));
  return (
    <div className="edited-copy" role="group" aria-label="Edited copy">
      <button
        type="button"
        ref={control}
        disabled={state.status === "draft"}
        aria-controls={status}
        aria-expanded={ready}
        onClick={() => {
          if (ready || checking) review.cancel();
          else void review.prepare();
        }}
      >
        {ready
          ? "Close review"
          : checking
            ? "Cancel check"
            : "Check edited copy"}
      </button>
      <div role="status" id={status} aria-atomic="true">
        {opening && (
          <p>
            The edited copy opens on <bdi>{sheetLabels(sheets)(opening)}</bdi>.
          </p>
        )}
        <Notice
          state={state}
          dataOnly={session.blocked.length === 0}
          location={location}
        />
      </div>
      {issue && (
        <button
          type="button"
          onClick={() => {
            if (review.goToIssue(state)) onLocate?.();
          }}
        >
          Go to {location}
        </button>
      )}
      {ready && (
        <button
          type="button"
          className="edited-download"
          aria-describedby={status}
          onClick={(event) => {
            const button = event.currentTarget;
            const focused = button.ownerDocument.activeElement === button;
            review.download(state, save);
            if (focused) control.current?.focus();
          }}
        >
          Download edited copy
        </button>
      )}
    </div>
  );
}

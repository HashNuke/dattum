import { columnName, type DeletionSummary } from "@dattam/core";
import { useId, useLayoutEffect, useRef } from "react";
import "./deletion-dialog.css";

export type DeletionRequest = {
  summary: DeletionSummary;
  decide: (accepted: boolean) => void;
};

/** The host owns the question. Only core can authorize the reviewed edit. */
export function confirmDeletion(
  signal: AbortSignal,
  show: (request: DeletionRequest | undefined) => void,
) {
  return (summary: DeletionSummary) =>
    new Promise<boolean>((resolve) => {
      if (signal.aborted) return resolve(false);
      const cancel = () => {
        show(undefined);
        resolve(false);
      };
      signal.addEventListener("abort", cancel, { once: true });
      show({
        summary,
        decide(accepted) {
          signal.removeEventListener("abort", cancel);
          resolve(accepted);
          // Let the waiting command consume the decision before unmounting
          // this dialog can release a deferred File menu reconfiguration.
          queueMicrotask(() => show(undefined));
        },
      });
    });
}
function quantity(n: number, name: string) {
  return n.toLocaleString("en-US") + " " + name + (n === 1 ? "" : "s");
}
function extent({ axis, start, count }: DeletionSummary) {
  const name = (i: number) => (axis === "row" ? String(i + 1) : columnName(i));
  return count === 1
    ? axis + " " + name(start)
    : axis + "s " + name(start) + "–" + name(start + count - 1);
}

/** Keep the confirm button separate from the default Enter and Escape action. */
export function DeletionDialog({ summary: s, decide }: DeletionRequest) {
  const dialog = useRef<HTMLDialogElement>(null);
  const cancel = useRef<HTMLButtonElement>(null);
  const title = useId(),
    description = useId();
  useLayoutEffect(() => {
    const el = dialog.current!;
    if (!el.open) el.showModal();
    cancel.current?.focus({ preventScroll: true });
  }, []);
  const g = s.geometry;
  const changes = [
    s.removedFormulas && quantity(s.removedFormulas, "formula") + " removed",
    s.rewrittenFormulas &&
      quantity(s.rewrittenFormulas, "formula") + " updated",
    g.shiftedFormats && quantity(g.shiftedFormats, "format range") + " moved",
    g.shiftedLayout &&
      (g.shiftedLayout === 1
        ? "1 merge or column width moved"
        : g.shiftedLayout.toLocaleString("en-US") +
          " merges or column widths moved"),
    g.removedMerges && quantity(g.removedMerges, "merge") + " removed",
    g.removedWidths && quantity(g.removedWidths, "column width") + " removed",
    g.removedFormats && quantity(g.removedFormats, "format range") + " removed",
    g.clippedFormats &&
      quantity(g.clippedFormats, "format range") + " shortened",
  ].filter(Boolean);
  function close(accepted: boolean) {
    dialog.current?.close();
    decide(accepted);
  }
  return (
    <dialog
      ref={dialog}
      className="worksheet-deletion"
      aria-labelledby={title}
      aria-describedby={description}
      onCancel={(event) => {
        event.preventDefault();
        close(false);
      }}
    >
      <h2 id={title}>Delete {extent(s)}?</h2>
      <div
        id={description}
        className="deletion-effects"
        role="region"
        aria-label="Effects of deletion"
        tabIndex={0}
      >
        <p>
          {s.removed ? (
            <>
              This removes{" "}
              <strong>{quantity(s.removed, "populated cell")}</strong> from{" "}
              <strong>{s.sheetName}</strong>
              {s.outside
                ? ", including " +
                  s.outside.toLocaleString("en-US") +
                  " outside the selection"
                : ""}
              .
            </>
          ) : (
            <>
              There are no populated cells to remove from{" "}
              <strong>{s.sheetName}</strong>.
            </>
          )}{" "}
          {s.moved
            ? quantity(s.moved, "cell") +
              (s.moved === 1 ? " shifts " : " shift ") +
              (s.axis === "row" ? "up." : "left.")
            : ""}
        </p>
        {changes.length > 0 && <p>{changes.join(" · ")}</p>}
        {!!s.unchangedFormulas && (
          <p>
            {quantity(s.unchangedFormulas, "other formula")} may recalculate
            without a change to the formula text.
          </p>
        )}
        {!!s.dynamicFormulas && (
          <p>
            Text addresses in INDIRECT stay unchanged in{" "}
            {quantity(s.dynamicFormulas, "formula")}.
          </p>
        )}
        {!!s.brokenFormulas && (
          <p className="deletion-warning">
            {quantity(s.brokenFormulas, "formula")} will contain{" "}
            <strong>#REF!</strong>. XLSX download will be unavailable until you
            fix these references or undo the deletion.
          </p>
        )}
        <p>
          You can undo this deletion.
          {s.mayExpireUndo ? " Older undo steps may expire." : ""}
          {s.clearsRedo ? " This clears redo." : ""}
        </p>
      </div>
      <div className="deletion-buttons">
        <button ref={cancel} type="button" onClick={() => close(false)}>
          Cancel
        </button>
        <button type="button" onClick={() => close(true)}>
          Delete
        </button>
      </div>
    </dialog>
  );
}

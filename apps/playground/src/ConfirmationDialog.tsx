import { useId, useLayoutEffect, useRef, type ReactNode } from "react";
import type { ConfirmationRequest } from "@dattum/core";
import { X } from "lucide-react";
import "./confirmation-dialog.css";

/** Render a host decision. The view can answer the question but cannot
 * perform the change. The controller handles duplicate and late answers. */
export function ConfirmationDialog({
  request,
  children,
  onWithdraw,
  region = "Effects of this change",
}: {
  request: ConfirmationRequest<unknown>;
  children?: ReactNode;
  region?: string;
  /** Restore focus when an external change removes the still-open question. */
  onWithdraw?: () => void;
}) {
  const dialog = useRef<HTMLDialogElement>(null);
  const presentation = useRef(0);
  const cancel = useRef<HTMLButtonElement>(null);
  const mute = useRef<HTMLInputElement>(null);
  const effects = useRef<HTMLDivElement>(null);
  const title = useId(),
    description = useId();
  useLayoutEffect(() => {
    const node = dialog.current!;
    const visit = ++presentation.current;
    // React can reuse the dialog when a new decision arrives before
    // delayed cleanup. Never carry consent or a scroll offset forward.
    if (mute.current) mute.current.checked = false;
    try {
      if (!node.open) node.showModal();
      // Closed dialogs do not have a scrollable layout box.
      node.scrollTop = 0;
      effects.current!.scrollTop = 0;
      cancel.current?.focus({ preventScroll: true });
    } catch {
      request.answer("cancel");
    }
    return () => {
      // StrictMode replays layout effects without removing the element.
      // An actual removal must still settle an unanswered request.
      const doc = node.ownerDocument;
      const ownedFocus = node.open && node.contains(doc.activeElement);
      queueMicrotask(() => {
        if (node.isConnected) return;
        request.answer("cancel");
        // Native close restores focus itself. On external withdrawal a
        // replacement dialog or another focused control takes precedence.
        if (
          presentation.current === visit &&
          ownedFocus &&
          doc.activeElement === doc.body
        )
          onWithdraw?.();
      });
    };
  }, [request, onWithdraw]);
  function close(accept = false) {
    request.answer(
      !accept ? "cancel" : mute.current?.checked ? "mute" : "accept",
    );
    dialog.current?.close();
  }
  return (
    <dialog
      ref={dialog}
      className="worksheet-confirmation"
      aria-labelledby={title}
      aria-describedby={description}
      onCancel={(event) => {
        event.preventDefault();
        close();
      }}
      onClose={(event) => {
        if (!event.currentTarget.open) request.answer("cancel");
      }}
    >
      <h2 id={title}>{request.title}</h2>
      <div
        id={description}
        ref={effects}
        className="confirmation-effects"
        role="region"
        aria-label={region}
        tabIndex={0}
      >
        {children ?? <p>{request.message}</p>}
        {request.muteLabel && (
          <label className="confirmation-mute">
            <input ref={mute} type="checkbox" />
            {request.muteLabel}
          </label>
        )}
      </div>
      <div className="confirmation-buttons">
        <button ref={cancel} type="button" onClick={() => close()}>
          Cancel
        </button>
        <button type="button" onClick={() => close(true)}>
          {request.action}
        </button>
      </div>
      <button
        className="confirmation-close"
        type="button"
        aria-label="Close"
        onClick={() => close()}
      >
        <X size={19} aria-hidden="true" />
      </button>
    </dialog>
  );
}

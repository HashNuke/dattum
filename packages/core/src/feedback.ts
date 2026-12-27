/** Non-blocking, user-facing information. No reply is expected. */
export type FeedbackMessage = Readonly<{
  severity: "info" | "warning" | "error";
  summary: string;
  detail?: string;
  /** Offer Undo only at this exact revision of the originating document. */
  undoRevision?: number;
  /** Accessible name for this edit’s Undo button. Use a neutral name when omitted. */
  undoLabel?: string;
}>;

/** A host-rendered decision. Supply presentation data without write authority. */
export type Confirmation<Detail> = Readonly<{
  title: string;
  message: string;
  /** A verb describing the consequence of accepting the prompt. */
  action: string;
  detail: Detail;
  /** Set only for a prompt that supports remembering an affirmative answer. */
  muteLabel?: string;
}>;

/** Mute means accept this request and opt into its stated suppression period. */
export type ConfirmationAnswer = "accept" | "mute" | "cancel";

/** The view must answer once or let disposal cancel the request. */
export type ConfirmationRequest<Detail> = Confirmation<Detail> &
  Readonly<{
    /** Reply once. Late replies are ignored and mute requires an offered label. */
    answer: (choice: ConfirmationAnswer) => void;
  }>;

/** Presentation hooks owned by a single mounted view. */
export type FeedbackOptions<Detail> = Readonly<{
  /** Present a request and call its answer method. Missing or failed presentation cancels. */
  present?: (request: ConfirmationRequest<Detail>) => void | Promise<void>;
  /** Remove exactly this request. A new one may already be visible. */
  dismiss?: (request: ConfirmationRequest<Detail>) => void;
  /** Report a message without making the command wait for a decision. */
  notify?: (message: FeedbackMessage) => void;
  /** Aborting the owner is equivalent to disposal. */
  signal?: AbortSignal;
}>;

/** A view-scoped communication channel with one outstanding decision. */
export type Feedback<Detail> = Readonly<{
  /** Deliver a notice. A reporting failure cannot roll back a completed edit. */
  notify: (message: FeedbackMessage) => void;
  /** Ask for an explicit choice. Concurrent requests resolve to cancel.
   * Abort the optional signal to withdraw only this question. The channel
   * stays available for later replies and messages. */
  confirm: (
    question: Confirmation<Detail>,
    signal?: AbortSignal,
  ) => Promise<ConfirmationAnswer>;
  /** Check again just before committing an asynchronous decision. */
  closed: () => boolean;
  /** Cancel any pending decision and stop delivery. Safe to repeat. */
  dispose: () => void;
}>;

/**
 * Route feedback and confirmations to a host without importing a UI library.
 * A rejected presentation, dismissal, unknown reply or unavailable view
 * cancels the request. The caller still checks the exact target, revision
 * and authorizations after awaiting a decision. Only the caller may start
 * a suppression window, and only after the requested change succeeds.
 *
 * @example
 * ```ts
 * const view = createFeedback<number>({
 *   present(request) {
 *     request.answer(window.confirm(request.message) ? "accept" : "cancel");
 *   },
 * });
 * const result = await view.confirm({
 *   title: "Clear cells?", message: "Remove 3 values?", detail: 3, action: "Clear",
 * });
 * view.dispose();
 * ```
 */
export function createFeedback<Detail = unknown>({
  present,
  dismiss,
  notify,
  signal,
}: FeedbackOptions<Detail> = {}): Feedback<Detail> {
  let disposed = false,
    reading = false;
  let pending: ConfirmationRequest<Detail> | undefined;
  function dispose() {
    if (disposed) return;
    disposed = true;
    signal?.removeEventListener("abort", dispose);
    pending?.answer("cancel");
    // A view can outlive the session through an unanswered async callback.
    // Do not retain any host hooks through the old answer function.
    present = undefined;
    dismiss = undefined;
    notify = undefined;
    signal = undefined;
  }
  if (signal?.aborted) dispose();
  else signal?.addEventListener("abort", dispose, { once: true });
  // Secondary presentation errors have no effect on a settled choice.
  function deliver(send: () => unknown) {
    try {
      void Promise.resolve(send()).catch(() => undefined);
    } catch {
      /* The owning surface may already have unmounted. */
    }
  }
  return Object.freeze({
    dispose,
    closed: () => disposed,
    notify(message: FeedbackMessage) {
      if (!disposed && notify)
        deliver(() => {
          const value = Object.freeze({ ...message });
          return notify?.(value);
        });
    },
    confirm(
      question: Confirmation<Detail>,
      withdraw?: AbortSignal,
    ): Promise<ConfirmationAnswer> {
      if (disposed || reading || pending || !present || withdraw?.aborted)
        return Promise.resolve("cancel");
      // A host accessor can synchronously close the view or ask another
      // question. Reserve the slot before taking a presentation snapshot.
      reading = true;
      let snapshot: Confirmation<Detail>;
      try {
        snapshot = { ...question };
      } catch {
        return Promise.resolve("cancel");
      } finally {
        reading = false;
      }
      if (disposed || withdraw?.aborted) return Promise.resolve("cancel");
      return new Promise<ConfirmationAnswer>((resolve) => {
        // A custom view may reply during presentation and subsequently
        // throw. Never authorize a write until presentation itself succeeds.
        let ready = false;
        let reply: ConfirmationAnswer | undefined;
        // Aborting a review must also cancel an early affirmative answer
        // while an asynchronous presentation is still outstanding.
        function cancel() {
          finish("cancel");
        }
        function finish(choice: ConfirmationAnswer) {
          if (pending !== request) return;
          // A listener registered before ours may reply during abort dispatch.
          // The signal is already aborted even if our callback has yet to run.
          if (signal?.aborted || withdraw?.aborted) choice = "cancel";
          pending = undefined;
          withdraw?.removeEventListener("abort", cancel);
          withdraw = undefined;
          resolve(choice);
          if (dismiss) deliver(() => dismiss?.(request));
        }
        const request: ConfirmationRequest<Detail> = Object.freeze({
          ...snapshot,
          answer(choice: ConfirmationAnswer) {
            if (disposed) return finish("cancel");
            if (reply !== undefined || pending !== request) return;
            reply =
              choice === "accept" || (choice === "mute" && request.muteLabel)
                ? choice
                : "cancel";
            if (ready || reply === "cancel") finish(reply);
          },
        });
        pending = request;
        try {
          withdraw?.addEventListener("abort", cancel, { once: true });
          void Promise.resolve(present!(request)).then(
            () => {
              ready = true;
              if (reply) finish(reply);
            },
            () => finish("cancel"),
          );
        } catch {
          finish("cancel");
        }
      });
    },
  });
}

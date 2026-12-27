import type { Workbook } from "@dattum/core";
import type {
  XlsxPreservationReason,
  XlsxTextIssue,
  XlsxPreservationResult,
} from "@dattum/xlsx/preserve";
import {
  hiddenCopyRisk,
  untilCancelled,
  type ImportedSession,
} from "./local-xlsx.js";

type Details = Omit<
  Extract<XlsxPreservationResult, { status: "ready" }>,
  "bytes"
>;
export type CopyReview = Readonly<
  | {
      status:
        "idle" | "draft" | "checking" | "unchanged" | "stale" | "downloaded";
    }
  | { status: "failed"; stage: "prepare" | "download" }
  | {
      status: "refused";
      reason: XlsxPreservationReason;
      textIssue?: XlsxTextIssue;
    }
  | { status: "ready"; copy: Details }
>;

/** One instance belongs to one open review of a particular import. The
 * presentation can never save a buffer captured from an earlier render.
 * Unsubscribing the last view aborts pending work and drops the candidate. */
export function createCopyReview(session: ImportedSession) {
  const { presenter, source, original, preserve } = session;
  const listeners = new Set<() => void>();
  const initial = (): CopyReview => ({
    status: presenter.getSnapshot().mode === "navigate" ? "idle" : "draft",
  });
  let view = initial(),
    stop: (() => void) | undefined;
  let pending: AbortController | undefined;
  let book: Workbook | undefined,
    revision = 0,
    draftRevision = 0;
  let candidate: ArrayBuffer | undefined;
  let interrupted = false;
  function publish(next: CopyReview) {
    view = next;
    for (const listener of listeners) {
      try {
        listener();
      } catch {
        // A view cannot veto a published state or prevent the job from
        // starting. Keep private details from observer errors out of the UI.
      }
    }
  }
  function release() {
    const current = pending;
    pending = undefined;
    book = undefined;
    candidate = undefined;
    current?.abort();
  }
  function active() {
    return (
      listeners.size > 0 &&
      !presenter.isDisposed() &&
      session.original === original &&
      session.presenter === presenter &&
      session.source === source &&
      !hiddenCopyRisk(session, source.getWorkbook())
    );
  }
  function current() {
    const frame = presenter.getSnapshot();
    return (
      active() &&
      frame.mode === "navigate" &&
      frame.book === book &&
      frame.revision === revision &&
      session.getDraftRevision() === draftRevision &&
      source.getWorkbook() === book &&
      source.getChangeRevision() === revision
    );
  }
  function refresh() {
    const editing = presenter.getSnapshot().mode !== "navigate";
    if (book && !current()) {
      interrupted = view.status === "checking" || view.status === "ready";
      release();
      publish({ status: editing ? "draft" : interrupted ? "stale" : "idle" });
    } else if (editing && view.status !== "draft") publish({ status: "draft" });
    else if (!editing && view.status === "draft") {
      publish({ status: interrupted ? "stale" : "idle" });
      interrupted = false;
    }
  }
  function subscribe(listener: () => void) {
    listeners.add(listener);
    if (!stop) {
      stop = presenter.subscribe(refresh);
      refresh();
    }
    return () => {
      if (!listeners.delete(listener) || listeners.size) return;
      stop?.();
      stop = undefined;
      release();
      interrupted = false;
      view = initial();
    };
  }
  async function prepare() {
    if (!preserve || !active() || pending || candidate) return;
    const frame = presenter.getSnapshot();
    if (frame.mode !== "navigate") return;
    book = frame.book;
    revision = frame.revision;
    draftRevision = session.getDraftRevision();
    interrupted = false;
    if (!current()) {
      refresh();
      return;
    }
    const job = (pending = new AbortController());
    publish({ status: "checking" });
    try {
      const result = await untilCancelled(job.signal, () =>
        preserve(original, frame.book, { signal: job.signal }),
      );
      if (job !== pending) return;
      if (!current()) {
        refresh();
        return;
      }
      pending = undefined;
      if (result.status === "ready") {
        const { bytes, ...copy } = result;
        candidate = bytes;
        publish({ status: "ready", copy });
      } else publish(result);
    } catch {
      if (job !== pending) return;
      if (!current()) {
        refresh();
        return;
      }
      pending = undefined;
      publish({ status: "failed", stage: "prepare" });
    }
  }
  /** Follow the location from this specific check. Never cancel a newer
   * draft or switch a replacement workbook to the old sheet by ordinal. */
  function goToIssue(reviewed: CopyReview) {
    if (
      reviewed !== view ||
      reviewed.status !== "refused" ||
      !reviewed.textIssue ||
      !current()
    )
      return false;
    const frame = presenter.getSnapshot();
    const { sheetIndex, row, column } = reviewed.textIssue;
    const sheet = frame.book.sheets[sheetIndex];
    if (!sheet) return false;
    const point = { row, column };
    try {
      const landing = presenter.navigate(frame, {
        kind: "range",
        sheetId: sheet.id,
        anchor: point,
        extent: point,
      });
      // Synchronous listeners may start an edit or close this review during
      // navigation. Transfer focus only if this exact landing survived.
      return (
        !!landing &&
        reviewed === view &&
        current() &&
        presenter.getSnapshot() === landing
      );
    } catch {
      return false;
    }
  }
  function download(
    reviewed: CopyReview,
    save: (bytes: ArrayBuffer, name: string) => void,
  ) {
    // A handler from a replaced document, a cancelled draft or a previous
    // check cannot approve the next result, even at the same revision.
    if (reviewed !== view || reviewed.status !== "ready" || !candidate) return;
    if (!current()) {
      refresh();
      return;
    }
    const bytes = candidate;
    candidate = undefined;
    try {
      save(
        bytes,
        reviewed.copy.dialect === "strict"
          ? "workbook-edited-strict.xlsx"
          : "workbook-edited.xlsx",
      );
      if (view === reviewed) publish({ status: "downloaded" });
    } catch {
      if (view === reviewed) publish({ status: "failed", stage: "download" });
    }
  }
  function cancel() {
    release();
    interrupted = false;
    publish(initial());
  }
  return {
    getSnapshot: () => view,
    subscribe,
    prepare,
    goToIssue,
    download,
    cancel,
  };
}

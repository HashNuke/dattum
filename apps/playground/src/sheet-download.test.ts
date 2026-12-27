import { beforeEach, expect, it, vi } from "vitest";
import { createFeedback, type ConfirmationRequest } from "@dattum/core";
import { type XlsxExportReview } from "@dattum/xlsx";
import { createWorkspace } from "./workspace";
import { save } from "./save";
import { sheetDownload, type SheetDecision } from "./sheet-download";

vi.mock("./save", () => ({ save: vi.fn() }));
beforeEach(() => vi.mocked(save).mockClear());
type Phase = "startup" | "review" | "question" | "writing";
const bytes = new ArrayBuffer(16);
const facts: XlsxExportReview = {
  mode: "formatted",
  dialect: "strict",
  openingSheet: "Inventory",
  hidden: 1,
  veryHidden: 0,
};

async function held(step: Phase, visible = false, intervenes = false) {
  const store = createWorkspace();
  const { active: doc } = store.getSnapshot();
  if (doc.origin !== "authored") throw Error("Expected Sales");
  const { presenter: p } = doc;
  if (!visible) doc.visibility.hide(0, "sales");
  const { sheetId: other } = doc.sheets.add(doc.editor.getWorkbook().revision);
  p.activate("inventory");
  const snapshot = p.getSnapshot();
  const owner = new AbortController();
  const notify = vi.fn(),
    dismiss = vi.fn();
  const questions: ConfirmationRequest<SheetDecision>[] = [];
  const feedback = createFeedback<SheetDecision>({
    notify,
    dismiss,
    present(request) {
      questions.push(request);
      if (step !== "question") request.answer("accept");
    },
  });
  let release!: () => void;
  const wait = new Promise<void>((resolve) => {
    release = resolve;
  });
  const reviewXlsxExport = vi.fn<
    typeof import("./workbook-codec").reviewXlsxExport
  >(async () => {
    if (step === "review") await wait;
    return facts;
  });
  const exportXlsx = vi.fn<typeof import("./workbook-codec").exportXlsx>(
    async () => {
      if (step === "writing") await wait;
      return bytes;
    },
  );
  const load = vi.fn(async () => {
    if (step === "startup") await wait;
    return { reviewXlsxExport, exportXlsx };
  });
  let closed = false;
  if (intervenes) {
    // A previous observer can synchronously publish a second snapshot
    // before an ordinary subscriber sees the first one.
    p.subscribe(() => {
      if (p.getSnapshot().mode !== "navigate") p.cancel();
      else if (p.getSnapshot().sheetId !== snapshot.sheetId)
        p.activate(snapshot.sheetId);
    });
    store.subscribe(() => {
      if (store.getSnapshot().active !== doc) store.switchTo(doc.id);
    });
  }
  const command = sheetDownload(
    store,
    doc,
    feedback,
    owner.signal,
    "strict",
    load,
  );
  const pending = command.run({
    presenter: p,
    snapshot,
    origin: "bar",
    closed: () => closed,
  });
  await vi.waitFor(
    () => {
      if (step === "startup") expect(load).toHaveBeenCalledOnce();
      if (step === "review") expect(reviewXlsxExport).toHaveBeenCalledOnce();
      if (step === "question") expect(questions).toHaveLength(1);
      if (step === "writing") expect(exportXlsx).toHaveBeenCalledOnce();
    },
    { interval: 2 },
  );
  return {
    doc,
    p,
    other,
    snapshot,
    owner,
    store,
    questions,
    dismiss,
    notify,
    reviewXlsxExport,
    exportXlsx,
    close() {
      closed = true;
    },
    async finish() {
      release();
      questions[0]?.answer("accept");
      await pending;
    },
    dispose() {
      owner.abort();
      feedback.dispose();
      store.dispose();
    },
  };
}

for (const phase of ["startup", "review", "question", "writing"] as const) {
  it.each(["draft", "paste", "undo", "replace", "abort"] as const)(
    "invalidates " + phase + " permanently after %s",
    async (action) => {
      const job = await held(phase);
      const { p, doc, store, owner, snapshot } = job;
      try {
        if (action === "draft") {
          p.draft("pending");
          expect(p.getSnapshot().mode).toBe("edit");
          p.cancel();
        }
        if (action === "paste") {
          expect(p.previewPaste("new")).toBe(true);
          p.cancel();
        }
        if (action === "undo") {
          p.undo();
          p.redo();
        }
        if (action === "replace") {
          store.newBlank();
          store.switchTo(doc.id);
        }
        if (action === "abort") owner.abort();
        if (action === "draft" || action === "paste") {
          expect(p.getSnapshot().book).toBe(snapshot.book);
          expect(p.getSnapshot().mode).toBe("navigate");
        }
        if (phase === "question") expect(job.dismiss).toHaveBeenCalledOnce();
        if (phase === "review" || phase === "writing")
          expect(job.reviewXlsxExport.mock.calls[0][1].signal?.aborted).toBe(
            true,
          );
        await job.finish();
        expect(save).not.toHaveBeenCalled();
        if (phase === "startup")
          expect(job.reviewXlsxExport).not.toHaveBeenCalled();
        if (phase !== "writing") expect(job.exportXlsx).not.toHaveBeenCalled();
        if (["replace", "abort"].includes(action))
          expect(job.notify).not.toHaveBeenCalled();
        else
          expect(job.notify).toHaveBeenCalledExactlyOnceWith({
            severity: "warning",
            summary: expect.stringMatching(/Workbook changed/),
          });
      } finally {
        job.dispose();
      }
    },
  );
  it("tracks a round trip to a different tab during " + phase, async () => {
    const job = await held(phase);
    try {
      job.p.activate(job.other);
      if (phase !== "writing") job.p.activate("inventory");
      await job.finish();
      if (phase === "writing") {
        expect(save).toHaveBeenCalledExactlyOnceWith(
          bytes,
          "Spreadsheet-strict.xlsx",
        );
        expect(job.p.getSnapshot().sheetId).toBe(job.other);
        expect(job.exportXlsx.mock.calls[0]).toEqual(
          job.reviewXlsxExport.mock.calls[0],
        );
        expect(job.exportXlsx).toHaveBeenCalledExactlyOnceWith(
          job.snapshot.book,
          expect.objectContaining({
            includeHiddenSheets: true,
            source: "new",
            activeSheetId: "inventory",
            mode: "formatted",
            dialect: "strict",
          }),
        );
      } else {
        expect(job.exportXlsx).not.toHaveBeenCalled();
        expect(save).not.toHaveBeenCalled();
      }
    } finally {
      job.dispose();
    }
  });
}

it.each(["startup", "writing"] as const)(
  "stops an all-visible download after a draft starts and ends during %s",
  async (phase) => {
    const job = await held(phase, true);
    try {
      job.p.draft("pending");
      job.p.cancel();
      await job.finish();
      expect(job.reviewXlsxExport).not.toHaveBeenCalled();
      expect(save).not.toHaveBeenCalled();
    } finally {
      job.dispose();
    }
  },
);
it.each(["closed", "disposed"] as const)(
  "ignores late replies after the command or workspace is %s",
  async (state) => {
    const job = await held("question");
    try {
      if (state === "closed") job.close();
      else job.store.dispose();
      await job.finish();
      expect(job.exportXlsx).not.toHaveBeenCalled();
      expect(job.notify).not.toHaveBeenCalled();
      expect(save).not.toHaveBeenCalled();
    } finally {
      job.dispose();
    }
  },
);
it("requires a fresh affirmative answer and never allows suppression", async () => {
  const job = await held("question");
  try {
    const [q] = job.questions;
    expect(q.detail).toEqual(facts);
    expect(q.muteLabel).toBeUndefined();
    expect(q.action).toBe("Download");
    expect(JSON.stringify(q)).not.toContain("Sales");
    q.answer("mute");
    await job.finish();
    expect(job.exportXlsx).not.toHaveBeenCalled();
    expect(save).not.toHaveBeenCalled();
  } finally {
    job.dispose();
  }
});

for (const phase of ["startup", "review", "question", "writing"] as const) {
  it.each(["draft", "paste", "replace", "tab"] as const)(
    "remembers a reentrant %s during " + phase,
    async (change) => {
      const job = await held(phase, false, true);
      try {
        if (change === "draft") job.p.draft("pending");
        if (change === "paste")
          expect(job.p.previewPaste("pending")).toBe(true);
        if (change === "replace") job.store.newBlank();
        if (change === "tab") job.p.activate(job.other);
        expect(job.p.getSnapshot().sheetId).toBe(job.snapshot.sheetId);
        expect(job.p.getSnapshot().mode).toBe("navigate");
        expect(job.store.getSnapshot().active).toBe(job.doc);
        await job.finish();
        if (phase === "writing" && change === "tab") {
          expect(save).toHaveBeenCalledOnce();
          return;
        }
        expect(save).not.toHaveBeenCalled();
        if (phase !== "writing") expect(job.exportXlsx).not.toHaveBeenCalled();
        if (change === "replace") expect(job.notify).not.toHaveBeenCalled();
      } finally {
        job.dispose();
      }
    },
  );
}

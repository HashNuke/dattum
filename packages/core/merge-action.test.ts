import { expect, it, vi } from "vitest";
import {
  createWorkbook,
  createAuthoredWorkbook,
  createWorkbookPresenter,
  createWorksheetMenus,
  createFeedback,
  createDeadlines,
  cellTools,
  reviewedMerge,
  type MergeSummary,
  type ConfirmationRequest,
  type Deadlines,
  type ReferencePolicy,
} from "./src/index.js";

type Question = ConfirmationRequest<MergeSummary>;
function controller() {
  let now = 0;
  const deadlines = createDeadlines<symbol>({
    wall: () => now,
    elapsed: () => now,
  });
  return { deadlines, at: (ms: number) => (now = ms) };
}
function host(
  windows?: Deadlines<symbol>,
  policy?: ReferencePolicy,
  formulas = true,
) {
  const { editor, entry } = createAuthoredWorkbook({
    source: "new",
    formulas,
    workbook: createWorkbook([
      {
        id: "s",
        name: "Sales",
        cells: [
          { row: 0, column: 0, value: "Keep" },
          { row: 0, column: 1, value: false },
          { row: 1, column: 1, value: 0 },
          { row: 2, column: 1, value: { formula: "1+2" } },
          { row: 4, column: 1, value: { error: "#REF!" } },
        ],
      },
      { id: "t", name: "Other", cells: [{ row: 0, column: 1, value: "Tea" }] },
    ]),
  });
  const p = createWorkbookPresenter(editor, { entry });
  function select(row = 0) {
    p.select({ row, column: 0 });
    p.extend({ row, column: 1 });
  }
  const present = vi.fn((q: Question) => q.answer("accept"));
  const notify = vi.fn();
  const feedback = createFeedback<MergeSummary>({ present, notify });
  function mount() {
    const tools = cellTools({
      merge: reviewedMerge({ feedback, deadlines: windows, policy }),
    });
    return createWorksheetMenus(
      p,
      {},
      {
        bar: [tools.group],
        context: tools.group.items,
        ribbon: [tools.group],
        commands: tools.commands,
      },
    );
  }
  const menu = mount();
  select();
  return {
    editor,
    p,
    menu,
    mount,
    select,
    present,
    notify,
    feedback,
    merge: () => menu.run("mergeCells", "bar"),
  };
}

it("starts a five-minute decision only on success and never extends it on reuse", async () => {
  const { deadlines, at } = controller();
  const { p, menu, editor, notify, select, present, mount } = host(deadlines);
  present.mockImplementationOnce((q) => q.answer("mute"));
  await menu.run("mergeCells", "bar");
  expect(present).toHaveBeenCalledTimes(1);
  const first = present.mock.calls[0][0];
  expect(first.muteLabel).toMatch(/5 minutes/);
  expect(first.title).toContain("A1:B1");
  expect(first.message).toMatch(/A1/);
  expect(first.detail.removed).toBe(1);
  expect(notify.mock.calls[0][0]).toMatchObject({
    severity: "info",
    undoRevision: 1,
    undoLabel: "Undo merge",
  });
  menu.dispose();
  const reopened = mount();
  select(1);
  at(299999);
  await reopened.run("mergeCells", "ribbon");
  expect(editor.getChangeRevision()).toBe(2);
  expect(present).toHaveBeenCalledTimes(1);
  expect(notify.mock.calls[1][0].summary).toMatch(/1 value/);
  p.activate("t");
  select();
  await reopened.run("mergeCells", "context");
  expect(present).toHaveBeenCalledTimes(1);
  const other = host(deadlines);
  await other.merge();
  expect(other.present).toHaveBeenCalledTimes(1);
  p.activate("s");
  select(2);
  at(300000);
  await reopened.run("mergeCells", "bar");
  expect(present).toHaveBeenCalledTimes(2);
  expect(present.mock.calls[1][0].detail.removedFormulas).toBe(1);
  p.dispose();
  other.p.dispose();
});
it("never asks for empty interiors, and cancellation and normal acceptance do not suppress later prompts", async () => {
  const { deadlines } = controller();
  const { editor, p, select, present, notify, merge } = host(deadlines);
  select(3);
  await merge();
  expect(present).not.toHaveBeenCalled();
  expect(notify).not.toHaveBeenCalled();
  select();
  present.mockImplementationOnce((q) => q.answer("cancel"));
  await merge();
  expect(editor.getChangeRevision()).toBe(1);
  expect(notify).not.toHaveBeenCalled();
  await merge();
  select(1);
  await merge();
  expect(present).toHaveBeenCalledTimes(3);
  p.dispose();
});
it("still checks policy, formula grants and stored errors during the interval", async () => {
  let allowed = true;
  const { deadlines } = controller();
  const { editor, p, select, present, merge } = host(
    deadlines,
    { version: () => 0, allow: () => allowed },
    false,
  );
  present.mockImplementationOnce((q) => q.answer("mute"));
  await merge();
  select(1);
  allowed = false;
  await expect(merge()).rejects.toThrow(/protected/i);
  allowed = true;
  select(2);
  await expect(merge()).rejects.toThrow(/formula/i);
  select(4);
  await expect(merge()).rejects.toThrow(/protected/i);
  expect(present).toHaveBeenCalledTimes(1);
  expect(editor.getChangeRevision()).toBe(1);
  p.dispose();
});
it.each([
  "menu",
  "selection",
  "book",
  "feedback",
  "validator",
  "validation-disposal",
])("cannot apply or mute after a change to %s", async (kind) => {
  const { deadlines } = controller();
  const starts = vi.fn(deadlines.start);
  const { editor, p, menu, mount, select, present, feedback, notify, merge } =
    host({ ...deadlines, start: starts });
  let ask!: Question;
  present.mockImplementationOnce((q) => {
    ask = q;
  });
  const decision = merge();
  let release: (() => void) | undefined;
  if (kind === "selection") select(1);
  if (kind === "book")
    editor.apply(0, [{ sheetId: "s", row: 9, column: 0, value: 1 }]);
  if (kind === "menu") menu.dispose();
  if (kind === "validator")
    release = editor.registerValidator(() => {
      throw Error("blocked");
    });
  if (kind === "validation-disposal")
    release = editor.registerValidator(() => {
      menu.dispose();
      return [];
    });
  const before = editor.getWorkbook();
  ask.answer("mute");
  if (kind === "feedback") feedback.dispose();
  await decision.catch(() => undefined);
  release?.();
  expect(editor.getWorkbook()).toBe(before);
  expect(notify).not.toHaveBeenCalled();
  select();
  if (kind !== "feedback") {
    const next = mount();
    await next.run("mergeCells", "bar");
    expect(present).toHaveBeenCalledTimes(2);
    next.dispose();
  } else expect(starts).not.toHaveBeenCalled();
  p.dispose();
});
it("does not offer a timer without a store and ignores disposal during publication", async () => {
  const a = host();
  await a.merge();
  expect(a.present.mock.calls[0][0].muteLabel).toBeUndefined();
  a.p.dispose();
  const { deadlines } = controller();
  const b = host(deadlines);
  b.present.mockImplementationOnce((q) => q.answer("mute"));
  b.editor.subscribeChanges(() => {
    deadlines.dispose();
    b.feedback.dispose();
  });
  await b.merge();
  expect(b.editor.getChangeRevision()).toBe(1);
  expect(b.notify).not.toHaveBeenCalled();
  b.p.dispose();
});

it("does not display a stale question if a clock closes the command surface", async () => {
  const deadlines = createDeadlines<symbol>({
    elapsed: () => 0,
    wall: () => {
      h.menu.dispose();
      return 0;
    },
  });
  const h = host(deadlines);
  await h.merge();
  expect(h.present).not.toHaveBeenCalled();
  expect(h.editor.getChangeRevision()).toBe(0);
  h.p.dispose();
});
it.each(["report", "timer"])(
  "an injected %s failure cannot turn publication into failure",
  async (kind) => {
    const h = host();
    const post = vi.fn();
    const fail = () => {
      throw Error("view closed");
    };
    const action = reviewedMerge({
      feedback: { ...h.feedback, notify: kind === "report" ? fail : post },
      deadlines: {
        ...controller().deadlines,
        start: kind === "timer" ? fail : () => {},
      },
    });
    h.present.mockImplementationOnce((q) => q.answer("mute"));
    await action({
      presenter: h.p,
      snapshot: h.p.getSnapshot(),
      origin: "bar",
    });
    expect(h.editor.getChangeRevision()).toBe(1);
    if (kind === "timer") expect(post).toHaveBeenCalled();
    h.p.dispose();
  },
);

import { expect, it } from "vitest";
import {
  createAuthoredWorkbook,
  createWorkbook,
  createWorkbookPresenter,
  createWorksheetMenus,
  sheetCommand,
  parseAddress,
} from "./src/index.js";

function setup() {
  const { editor, sheets, entry } = createAuthoredWorkbook({
    source: "new",
    sheets: true,
    workbook: createWorkbook([
      { id: "a", name: "Sales" },
      { id: "b", name: "Other" },
    ]),
  });
  const p = createWorkbookPresenter(editor, { entry });
  const command = sheetCommand(sheets, p);
  const menus = createWorksheetMenus(
    p,
    {},
    { bar: [{ label: "Insert", items: [command.id] }], commands: [command] },
  );
  const ctx = () => ({
    origin: "bar" as const,
    presenter: p,
    snapshot: p.getSnapshot(),
  });
  return {
    editor,
    sheets,
    command,
    ctx,
    p,
    menus,
    add: () => menus.run("addSheet", "bar"),
    dispose() {
      menus.dispose();
      p.dispose();
    },
  };
}

it("adds and activates a blank sheet only in the invoking presenter", async () => {
  const { editor, p, menus, add, dispose } = setup();
  const sibling = createWorkbookPresenter(editor);
  expect(menus.items("bar", 0)[0]).toMatchObject({
    label: "Sheet",
    disabled: false,
  });
  await add();
  const id = editor.getWorkbook().sheets[2].id;
  expect(p.getSnapshot()).toMatchObject({
    sheetId: id,
    selection: parseAddress("A1"),
    revision: 1,
    mode: "navigate",
  });
  expect(sibling.getSnapshot().sheetId).toBe("a");
  expect(p.getSnapshot().book.sheets[2].name).toBe("Sheet 1");
  sibling.dispose();
  dispose();
});
it("requires the live authored presenter, current snapshot and same creation grant", () => {
  const a = setup(),
    b = setup();
  const old = a.ctx();
  a.p.select(parseAddress("D4"));
  const readonly = createWorkbookPresenter(a.editor);
  expect(() => a.command.run(old)).toThrow(/changed/);
  expect(() => a.command.run(b.ctx())).toThrow(/workbook/);
  expect(() =>
    a.command.run({
      ...old,
      presenter: readonly,
      snapshot: readonly.getSnapshot(),
    }),
  ).toThrow(/unavailable/);
  expect(() => a.command.run({ ...a.ctx(), presenter: { ...a.p } })).toThrow(
    /unavailable/,
  );
  expect(a.editor.getChangeRevision()).toBe(0);
  expect(b.editor.getChangeRevision()).toBe(0);
  readonly.dispose();
  a.dispose();
  b.dispose();
});
it.each(["paste", "draft"])(
  "protects the current %s across all entry points",
  (kind) => {
    const { p, menus, command, ctx, editor, dispose } = setup();
    if (kind === "paste") expect(p.previewPaste("2\t3")).toBe(true);
    else p.draft("new");
    const current = ctx();
    expect(menus.items("bar", 0)[0].disabled).toBe(true);
    expect(() => command.run(current)).toThrow(/edit|paste/i);
    expect(p.getSnapshot()).toBe(current.snapshot);
    expect(editor.history().undo).toBe(0);
    dispose();
  },
);
it.each(["menu", "guard", "validation"])(
  "checks %s lifetime before publication",
  (when) => {
    const { p, sheets, ctx, editor, dispose } = setup();
    const closed = when === "menu";
    let blocked = when === "guard";
    const command = sheetCommand(sheets, p, () => blocked);
    editor.registerValidator(() => {
      if (when === "validation") blocked = true;
      return [];
    });
    const before = p.getSnapshot();
    if (when === "guard") expect(command.enabled!(ctx())).toBe(false);
    try {
      command.run({ ...ctx(), closed: () => closed });
    } catch (e) {
      expect(String(e)).toMatch(/unavailable|changed|closed/i);
    }
    expect(p.getSnapshot()).toBe(before);
    expect(editor.history().undo).toBe(0);
    dispose();
  },
);
it.each(["draft", "select", "activate", "newer", "undo", "dispose"])(
  "leaves a later %s from a subscriber intact",
  async (kind) => {
    const { p, add, editor, dispose } = setup();
    editor.subscribeChanges((delta) => {
      if (delta.revision !== 1) return;
      if (kind === "draft") p.draft("entered later");
      if (kind === "select") p.select(parseAddress("C2"));
      if (kind === "activate") p.activate("b");
      if (kind === "newer")
        editor.apply(1, [{ sheetId: "b", row: 0, column: 0, value: 1 }]);
      if (kind === "undo") editor.undo();
      if (kind === "dispose") p.dispose();
    });
    await add();
    if (kind !== "dispose")
      expect(p.getSnapshot().sheetId).toBe(kind === "activate" ? "b" : "a");
    if (kind === "select")
      expect(p.getSnapshot().selection).toEqual(parseAddress("C2"));
    if (kind === "draft") expect(p.commit()).toBe(true);
    if (kind === "undo") expect(editor.getWorkbook().sheets.length).toBe(2);
    dispose();
  },
);

it("rejects a copied grant that still closes over a different document", () => {
  const a = setup(),
    b = setup();
  expect(() =>
    sheetCommand({ ...a.sheets, editor: b.editor }, b.p).run(b.ctx()),
  ).toThrow();
  expect(a.editor.getChangeRevision()).toBe(0);
  expect(b.editor.getChangeRevision()).toBe(0);
  a.dispose();
  b.dispose();
});
it("distinguishes authored views created from the same immutable workbook", () => {
  const workbook = createWorkbook([{ id: "s", name: "Sales" }]);
  const a = createAuthoredWorkbook({ source: "new", workbook, sheets: true });
  const b = createAuthoredWorkbook({ source: "new", workbook, sheets: true });
  const p = createWorkbookPresenter(b.editor, { entry: b.entry });
  expect(
    sheetCommand(a.sheets, p).enabled!({
      origin: "bar",
      snapshot: p.getSnapshot(),
    }),
  ).toBe(false);
  p.dispose();
});
it.each(["blocked", "disposed", "throw"])(
  "keeps a published add successful when a host becomes %s",
  (mode) => {
    const { editor, p, sheets, ctx, dispose } = setup();
    const command = sheetCommand(
      sheets,
      p,
      () => mode === "blocked" && editor.getChangeRevision() > 0,
    );
    const closed = () => {
      if (editor.getChangeRevision() > 0) {
        if (mode === "disposed") p.dispose();
        if (mode === "throw") throw Error("detached");
      }
      return false;
    };
    expect(() => command.run({ ...ctx(), closed })).not.toThrow();
    expect(editor.getChangeRevision()).toBe(1);
    expect(p.getSnapshot().sheetId).toBe("a");
    dispose();
  },
);

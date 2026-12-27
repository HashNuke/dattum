import { expect, it, vi } from "vitest";
import {
  createAuthoredWorkbook,
  createRestorableWorkbook,
  createWorkbook,
  createWorkbookPresenter,
  createWorksheetMenus,
  sheetVisibilityCommands,
  type HiddenSheetSearch,
  type MenuCommand,
} from "./src/index.js";
import {
  visibilityBook as workbook,
  visibilitySession,
} from "./visibility-session.js";

const source = "new";
function setup() {
  const { editor, visibility } = createAuthoredWorkbook({
    source,
    workbook,
    visibility: true,
  });
  const p = createWorkbookPresenter(editor);
  const invoke = (command: MenuCommand, closed?: () => boolean) =>
    command.run({
      presenter: p,
      snapshot: p.getSnapshot(),
      origin: "bar",
      closed,
    });
  const enabled = (command: MenuCommand) =>
    command.enabled?.({ origin: "bar", snapshot: p.getSnapshot() });
  return { editor, visibility, p, invoke, enabled };
}
it("runs the same Hide and Show from a menu or button without silently switching back", async () => {
  const { editor, p, visibility, enabled } = setup();
  let request!: HiddenSheetSearch;
  const commands = sheetVisibilityCommands(visibility, p, (search) => {
    request = search;
    const page = search("sales");
    expect(page).toEqual({
      matches: [{ id: "a", label: "1 · Sales" }],
      more: false,
    });
    return page.matches[0].id;
  });
  const menu = createWorksheetMenus(
    p,
    {},
    {
      bar: [{ label: "View", items: ["hideSheet", "hiddenSheets"] }],
      commands: [commands.hide!, commands.show],
    },
  );
  try {
    expect(enabled(commands.hide!)).toBe(true);
    await menu.run("hideSheet", "bar");
    expect(p.getSnapshot().sheetId).toBe("b");
    expect(enabled(commands.hide!)).toBe(false);
    await menu.run("hiddenSheets", "bar");
    expect(p.getSnapshot()).toMatchObject({ sheetId: "b", revision: 2 });
    expect(editor.getWorkbook().sheets[0].visibility).toBeUndefined();
    expect(request("sales").matches).toEqual([]);
    expect(enabled(commands.hide!)).toBe(true);
  } finally {
    menu.dispose();
    p.dispose();
  }
});

it("never authorizes a copy, a foreign view with the exact same initial snapshot or a disposed one", async () => {
  const { editor, p, visibility, invoke } = setup();
  const other = visibilitySession(workbook);
  const q = createWorkbookPresenter(other.editor);
  const choose = vi.fn();
  try {
    expect(q.getSnapshot().book).toBe(p.getSnapshot().book);
    expect(() =>
      sheetVisibilityCommands({ ...visibility }, p, choose),
    ).toThrow();
    expect(() =>
      sheetVisibilityCommands(visibility, { ...p }, choose),
    ).toThrow();
    expect(() => sheetVisibilityCommands(visibility, q, choose)).toThrow();
    const commands = sheetVisibilityCommands(visibility, p, choose);
    expect(
      commands.show.enabled?.({ snapshot: q.getSnapshot(), origin: "bar" }),
    ).toBe(false);
    await expect(async () =>
      commands.show.run({
        presenter: q,
        snapshot: q.getSnapshot(),
        origin: "bar",
      }),
    ).rejects.toThrow();
    p.dispose();
    expect(() => sheetVisibilityCommands(visibility, p, choose)).toThrow();
    await expect(async () => invoke(commands.hide!)).rejects.toThrow();
    expect(choose).not.toHaveBeenCalled();
    expect(editor.getChangeRevision()).toBe(0);
  } finally {
    p.dispose();
    q.dispose();
  }
});

it.each(["host", "closed", "view", "revision", "draft", "cancel"] as const)(
  "rechecks a delayed Show after %s changes",
  async (mode) => {
    const { p, editor, visibility, invoke, enabled } = setup();
    let resolve!: (id?: string) => void;
    const wait = new Promise<string | undefined>((r) => (resolve = r));
    let blocked = false,
      closed = false;
    let choices!: HiddenSheetSearch;
    const commands = sheetVisibilityCommands(
      visibility,
      p,
      (search) => {
        choices = search;
        return wait;
      },
      () => blocked,
    );
    try {
      const pending = invoke(commands.show, () => closed);
      expect(choices().matches).toHaveLength(2);
      if (mode === "closed") closed = true;
      if (mode === "host") blocked = true;
      if (mode === "view") p.select({ row: 1, column: 1 });
      if (mode === "draft") p.draft("pending");
      if (mode === "revision")
        editor.apply(0, [{ sheetId: "a", row: 0, column: 0, value: 7 }]);
      if (mode !== "cancel") expect(choices().matches).toEqual([]);
      resolve(mode === "cancel" ? undefined : "c");
      if (mode === "closed" || mode === "cancel") await pending;
      else await expect(pending).rejects.toThrow();
      expect(choices().matches).toEqual([]);
      expect(editor.getChangeRevision()).toBe(mode === "revision" ? 1 : 0);
      expect(visibility.getSnapshot().hidden).toBe(2);
      if (mode === "draft" || mode === "host")
        expect(enabled(commands.show)).toBe(false);
    } finally {
      p.dispose();
    }
  },
);

it("caps search, disambiguates similar spoken labels and omits unavailable actions and names", async () => {
  const { editor, visibility } = createRestorableWorkbook({
    source: "unprotected-import",
    workbook: createWorkbook([
      ...workbook.sheets.map((s) => ({
        id: s.id,
        name: s.name,
        visibility: s.visibility,
      })),
      ...Array.from({ length: 80 }, (_, i) => ({
        id: "item" + i,
        name: "Request " + i,
        visibility: "hidden" as const,
      })),
    ]),
  });
  const p = createWorkbookPresenter(editor);
  const commands = sheetVisibilityCommands(visibility, p, (search) => {
    expect(search().matches).toHaveLength(50);
    expect(search().more).toBe(true);
    expect(search("Internal").matches).toEqual([]);
    expect(search(" tax  R ").matches.map((m) => m.label)).toEqual([
      "1 · Tax Rates",
      "2 · Tax  Rates",
    ]);
    return search("Request 79").matches[0].id;
  });
  try {
    expect(commands).not.toHaveProperty("hide");
    await commands.show.run({
      presenter: p,
      snapshot: p.getSnapshot(),
      origin: "bar",
    });
    expect(editor.getWorkbook().sheets.at(-1)?.visibility).toBeUndefined();
    expect(p.getSnapshot().sheetId).toBe("a");
  } finally {
    p.dispose();
  }
});

it("commits against the same snapshot that passed the ownership check", async () => {
  const { p, visibility, editor } = setup();
  const commands = sheetVisibilityCommands(visibility, p, () => undefined);
  try {
    const first = p.getSnapshot();
    let reads = 0;
    await commands.hide!.run({
      presenter: p,
      origin: "bar",
      get snapshot() {
        return reads++ === 0 ? first : { ...first, sheetId: "b" };
      },
    });
    expect(reads).toBe(1);
    expect(editor.getWorkbook().sheets[0].visibility).toBe("hidden");
    expect(p.getSnapshot().sheetId).toBe("b");
  } finally {
    p.dispose();
  }
});

it("withdraws choices if a separate view starts editing while the picker is open", async () => {
  const { editor, p, visibility, invoke } = setup();
  const other = createWorkbookPresenter(editor);
  const commands = sheetVisibilityCommands(visibility, p, (search) => {
    expect(search().matches.length).toBe(2);
    other.draft("pending");
    expect(search().matches).toEqual([]);
    return "c";
  });
  try {
    await expect(invoke(commands.show)).rejects.toThrow(
      expect.objectContaining({ code: "pending" }),
    );
    expect(editor.getChangeRevision()).toBe(0);
    expect(other.getSnapshot().draft).toBe("pending");
  } finally {
    other.dispose();
    p.dispose();
  }
});

it("can reach a trailing exact match even after fifty other names share its entire text", async () => {
  const { editor, visibility } = createRestorableWorkbook({
    source: "unprotected-import",
    workbook: createWorkbook([
      { id: "a", name: "Sales" },
      ...Array.from({ length: 50 }, (_, i) => ({
        id: "r" + i,
        name: "Report " + (i + 1),
        visibility: "hidden" as const,
      })),
      { id: "last", name: "Report", visibility: "hidden" },
    ]),
  });
  const p = createWorkbookPresenter(editor);
  const { show } = sheetVisibilityCommands(visibility, p, (search) => {
    const first = search("Report");
    expect(first.more).toBe(true);
    expect(first.matches.at(-1)?.label).toBe("Report 50");
    const second = search("Report", first.matches.length);
    expect(second).toEqual({
      more: false,
      matches: [{ id: "last", label: "Report" }],
    });
    expect(() => search("", -1)).toThrow(RangeError);
    expect(() => search("", 0.5)).toThrow(RangeError);
    return second.matches[0].id;
  });
  try {
    await show.run({ origin: "bar", snapshot: p.getSnapshot(), presenter: p });
    expect(editor.getWorkbook().sheets.at(-1)?.visibility).toBeUndefined();
  } finally {
    p.dispose();
  }
});

it.each(["host", "menu", "selection"] as const)(
  "checks the %s again after validation for Hide and Show",
  async (mode) => {
    for (const id of ["hideSheet", "hiddenSheets"]) {
      const { editor, p, visibility } = setup();
      let blocked = false;
      const commands = sheetVisibilityCommands(
        visibility,
        p,
        () => "c",
        () => blocked,
      );
      const menus = createWorksheetMenus(
        p,
        {},
        {
          bar: [{ label: "View", items: ["hideSheet", "hiddenSheets"] }],
          commands: [commands.hide!, commands.show],
        },
      );
      const stop = editor.registerValidator(() => {
        if (mode === "menu") menus.dispose();
        if (mode === "host") blocked = true;
        if (mode === "selection") p.activate("b");
        return [];
      });
      try {
        const initial = editor.getWorkbook();
        await expect(menus.run(id, "bar")).rejects.toThrow(
          expect.objectContaining({ code: "stale" }),
        );
        expect(editor.getWorkbook()).toBe(initial);
        expect(editor.history()).toMatchObject({ undo: 0, redo: 0 });
        stop();
        // A refused command must not leave the temporary validator behind.
        visibility.hide(0, "a");
        expect(editor.getChangeRevision()).toBe(1);
      } finally {
        stop();
        menus.dispose();
        p.dispose();
      }
    }
  },
);

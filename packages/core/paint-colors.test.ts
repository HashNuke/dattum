import { it, expect, vi } from "vitest";
import {
  createWorkbook,
  createWorkbookEditor,
  createWorkbookPresenter,
  createWorksheetMenus,
  fontTools,
  paintColors,
  appearanceAt,
} from "./src/index.js";

const a = { row: 0, column: 0, sheetId: "s" },
  b = { ...a, column: 1 };
function setup() {
  const editor = createWorkbookEditor(
    createWorkbook([{ name: "Sheet", id: "s" }]),
  );
  const p = createWorkbookPresenter(editor);
  const tools = fontTools({ repeatColors: true });
  const menu = createWorksheetMenus(p, {}, tools);
  const item = (id: string) => menu.items("ribbon", 1).find((i) => i.id === id);
  const pick = (id: string, key: string, snapshot = p.getSnapshot()) =>
    menu.run(id, "ribbon", { key, snapshot });
  return { editor, p, tools, menu, item, pick };
}

it("repeats an explicit color once without toggling or changing the other attributes", async () => {
  const { editor, p, menu, item, pick } = setup();
  expect(item("fill")).toBeUndefined();
  expect(item("fontColor")).toBeUndefined();
  expect(item("fillColor")?.current).toBe("reset");
  expect(item("textColor")?.current).toBe("reset");
  const colors = paintColors(p);
  expect(colors.getSnapshot()).toEqual({
    fill: { label: "Yellow", swatch: "#FFF2A8" },
    color: { label: "Red", swatch: "#BB2633" },
  });
  const changed = vi.fn();
  const stop = colors.subscribe(changed);
  await pick("fillColor", "#D8F3DE");
  expect(editor.history().undo).toBe(1);
  await pick("textColor", "#25549F");
  const paints = colors.getSnapshot();
  expect(paints).toEqual({
    fill: { label: "Mint", swatch: "#D8F3DE" },
    color: { label: "Blue", swatch: "#25549F" },
  });
  expect(Object.isFrozen(paints)).toBe(true);
  expect(Object.isFrozen(paints.fill)).toBe(true);
  p.select(b);
  expect(item("fillColor")?.current).toBe("reset");
  await menu.run("bold", "ribbon");
  await menu.run("applyFill", "ribbon");
  await menu.run("applyTextColor", "ribbon");
  const count = editor.history().undo;
  await menu.run("applyTextColor", "ribbon");
  expect(editor.history().undo).toBe(count);
  expect(appearanceAt(editor.getWorkbook(), b)).toEqual({
    bold: true,
    fill: "#D8F3DE",
    color: "#25549F",
  });
  p.undo();
  expect(appearanceAt(editor.getWorkbook(), b)?.color).toBeUndefined();
  p.extend(a);
  expect(item("textColor")?.current).toBe("mixed");
  expect(item("fillColor")?.current).toBe("#D8F3DE");
  await pick("fillColor", "reset");
  expect(item("fillColor")?.current).toBe("reset");
  expect(colors.getSnapshot()).toBe(paints);
  expect(changed).toHaveBeenCalledTimes(2);
  stop();
  await pick("fillColor", "#000000");
  expect(changed).toHaveBeenCalledTimes(2);
  menu.dispose();
  p.dispose();
});

it("retains paints across menu remounts on one presenter, even when choosing an already applied color", async () => {
  const { editor, p, tools, menu, pick } = setup();
  const other = createWorkbookPresenter(editor);
  const shared = createWorksheetMenus(other, {}, tools);
  await pick("fillColor", "#D8F3DE");
  expect(paintColors(other).getSnapshot().fill.label).toBe("Yellow");
  menu.dispose();
  const next = createWorksheetMenus(p, {}, fontTools({ repeatColors: true }));
  p.select(b);
  await next.run("applyFill", "ribbon");
  expect(appearanceAt(editor.getWorkbook(), b)?.fill).toBe("#D8F3DE");
  const listener = vi.fn();
  const stop = paintColors(other).subscribe(listener);
  await shared.run("fillColor", "ribbon", {
    key: "#D8F3DE",
    snapshot: other.getSnapshot(),
  });
  expect(listener).toHaveBeenCalledOnce();
  expect(paintColors(other).getSnapshot().fill.label).toBe("Mint");
  stop();
  shared.dispose();
  next.dispose();
  other.dispose();
  p.dispose();
});

it("leaves both paints alone after stale, disabled, failed and unregistered choices", async () => {
  const { editor, p, menu, item, pick } = setup();
  const before = paintColors(p).getSnapshot();
  const stale = p.getSnapshot();
  p.select(b);
  await expect(pick("fillColor", "#D8F3DE", stale)).rejects.toThrow();
  await expect(pick("textColor", "#123456")).rejects.toThrow();
  const unlock = editor.registerValidator(() => [
    { field: "formats", code: "locked", message: "locked" },
  ]);
  await expect(pick("textColor", "#25549F")).rejects.toThrow(/locked/);
  unlock();
  p.draft("pending");
  expect(item("applyFill")?.disabled).toBe(true);
  await expect(pick("fillColor", "#D8F3DE")).rejects.toThrow();
  expect(paintColors(p).getSnapshot()).toBe(before);
  expect(editor.history().undo).toBe(0);
  menu.dispose();
  p.dispose();
});

it.each(["#25549F", "#FFF2A8"])(
  "keeps the last accepted paint when another surface paints %s during publication",
  async (key) => {
    const { editor, p, tools, menu, pick } = setup();
    const other = createWorksheetMenus(p, {}, tools);
    let nested: Promise<void> | undefined;
    const stop = p.subscribe(() => {
      stop();
      nested = other.run("fillColor", "ribbon", {
        key,
        snapshot: p.getSnapshot(),
      });
    });
    await pick("fillColor", "#D8F3DE");
    await nested;
    expect(appearanceAt(editor.getWorkbook(), a)?.fill).toBe(key);
    expect(paintColors(p).getSnapshot().fill.swatch).toBe(key);
    other.dispose();
    menu.dispose();
    p.dispose();
  },
);

it("rejects unknown paint keys before formatting if a host extends the built-in descriptor", async () => {
  const { editor, p, tools, menu } = setup();
  const other = createWorksheetMenus(
    p,
    {},
    {
      ...tools,
      commands: tools.commands.map((c) =>
        c.id === "fillColor" && "choices" in c
          ? {
              ...c,
              choices: [...c.choices, { key: "#ABCDEF", label: "Custom" }],
            }
          : c,
      ),
    },
  );
  await expect(
    other.run("fillColor", "ribbon", {
      key: "#ABCDEF",
      snapshot: p.getSnapshot(),
    }),
  ).rejects.toThrow();
  expect(appearanceAt(editor.getWorkbook(), a)).toBeUndefined();
  expect(editor.history().undo).toBe(0);
  other.dispose();
  menu.dispose();
  p.dispose();
});

it("respects unmounting a second subscriber while notifying", async () => {
  const { p, menu, pick } = setup();
  const paints = paintColors(p);
  const stop = paints.subscribe(() => other());
  const listener = vi.fn();
  const other = paints.subscribe(listener);
  await pick("fillColor", "#D8F3DE");
  expect(listener).not.toHaveBeenCalled();
  stop();
  menu.dispose();
  p.dispose();
});

it("continues accepting host-added RGB entries on ordinary fontTools palettes", async () => {
  const { editor, p, menu } = setup();
  const fonts = fontTools();
  const other = createWorksheetMenus(
    p,
    {},
    {
      ...fonts,
      commands: fonts.commands.map((c) =>
        c.id === "fillColor"
          ? {
              ...c,
              choices: [...c.choices, { key: "#ABCDEF", label: "Custom" }],
            }
          : c,
      ),
    },
  );
  await other.run("fillColor", "ribbon", {
    key: "#ABCDEF",
    snapshot: p.getSnapshot(),
  });
  expect(appearanceAt(editor.getWorkbook(), a)?.fill).toBe("#ABCDEF");
  expect(editor.history().undo).toBe(1);
  other.dispose();
  menu.dispose();
  p.dispose();
});

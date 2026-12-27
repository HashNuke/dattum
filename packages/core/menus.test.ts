import { it, expect, vi } from "vitest";
import {
  createSpreadsheet,
  createWorkbook,
  createWorkbookPresenter,
  createWorksheetMenus,
} from "./src/index.js";
function setup() {
  return createWorkbookPresenter(
    createSpreadsheet({
      workbook: createWorkbook([{ id: "s", name: "Sheet" }]),
    }),
  );
}
it("rechecks shared commands and reviews a paste as one undo step", async () => {
  const p = setup(),
    write = vi.fn(),
    m = createWorksheetMenus(p, { write, read: async () => "Tea\t42" });
  expect(m.items("bar", 0).find((a) => a.id === "undo")?.disabled).toBe(true);
  await m.run("paste", "context");
  expect(p.getSnapshot().mode).toBe("review");
  await expect(m.run("copy", "bar")).rejects.toThrow(/unavailable/i);
  p.confirmPaste();
  p.extend({ row: 0, column: 1 });
  await m.run("copy", "context");
  expect(write).toHaveBeenCalledWith("Tea\t42");
  await m.run("undo", "bar");
  expect(p.getSnapshot().draft).toBe("");
  await m.run("redo", "context");
  expect(p.getSnapshot().draft).toBe("Tea");
  m.dispose();
  p.dispose();
});
it("keeps reduced layouts independent and supports trusted host actions", async () => {
  const p = setup(),
    run = vi.fn();
  const m = createWorksheetMenus(
    p,
    {},
    {
      bar: [{ label: "Tools", items: ["host:inspect"] }],
      context: [],
      commands: [{ id: "host:inspect", label: "Inspect", run }],
    },
  );
  expect(m.items("context")).toEqual([]);
  await m.run("host:inspect", "bar");
  expect(run).toHaveBeenCalledWith(
    expect.objectContaining({ origin: "bar", snapshot: p.getSnapshot() }),
  );
  await expect(m.run("host:inspect", "context")).rejects.toThrow();
  expect(() =>
    createWorksheetMenus(
      p,
      {},
      { commands: [{ id: "undo", label: "Other", run }] },
    ),
  ).toThrow();
  expect(() => createWorksheetMenus(p, {}, { context: ["unknown"] })).toThrow();
  m.dispose();
  p.dispose();
});
it("discards delayed clipboard reads after navigation or disposal", async () => {
  const p = setup();
  for (const dispose of [false, true]) {
    const m = createWorksheetMenus(p, { read: async () => "late" });
    const pending = m.run("paste", "context");
    if (dispose) m.dispose();
    else p.move(1, 0, false);
    await expect(pending).rejects.toThrow(/changed/i);
    expect(p.getSnapshot().mode).toBe("navigate");
    m.dispose();
  }
  p.dispose();
});
it("handles an omitted bar and fails closed during command evaluation", async () => {
  const p = setup(),
    run = vi.fn();
  const m = createWorksheetMenus(
    p,
    {},
    {
      bar: [],
      context: ["host:test"],
      commands: [
        {
          id: "host:test",
          label: "Test",
          run,
          enabled: () => {
            m.dispose();
            return true;
          },
        },
      ],
    },
  );
  expect(m.items("bar")).toEqual([]);
  await expect(m.run("host:test", "context")).rejects.toThrow();
  expect(run).not.toHaveBeenCalled();
  p.dispose();
});
it("blocks nested and nonboolean availability decisions", async () => {
  const p = setup(),
    run = vi.fn();
  let nested: Promise<void> | undefined;
  const m = createWorksheetMenus(
    p,
    {},
    {
      context: ["host:a", "host:b"],
      commands: [
        {
          id: "host:a",
          label: "A",
          run,
          enabled: () => {
            nested = m.run("host:b", "context");
            return Promise.resolve(false) as unknown as boolean;
          },
        },
        { id: "host:b", label: "B", run },
      ],
    },
  );
  await expect(m.run("host:a", "context")).rejects.toThrow();
  await expect(nested).rejects.toThrow();
  expect(run).not.toHaveBeenCalled();
  m.dispose();
  p.dispose();
});
const ribbon = [{ label: "Paper", items: ["app:paper"] }];
const paper = () => ({
  id: "app:paper",
  label: "Paper",
  choices: [
    { key: "a4", label: "A4" },
    { key: "letter", label: "US Letter", swatch: "#FFFFEE" },
  ],
  current: () => "a4" as string | undefined,
  choose: vi.fn(),
});
it("validates and freezes ordered ribbon choices and keeps them off other surfaces", () => {
  const p = setup(),
    command = paper();
  const build = (extra: object) =>
    createWorksheetMenus(p, {}, { ribbon, commands: [command], ...extra });
  for (const bad of [
    { choices: [] },
    { choices: [{ key: " ", label: "Page" }] },
    { choices: [{ key: "mixed", label: "Mixed" }] },
    { choices: [{ key: "a", label: "" }] },
    { choices: [...command.choices, command.choices[0]] },
    { choices: [{ key: "bad", label: "Bad", swatch: "red" }] },
    { current: true },
    { choose: null },
    { run: vi.fn() },
    { pressed: vi.fn() },
  ])
    expect(() => build({ commands: [{ ...command, ...bad }] })).toThrow();
  expect(() => build({ bar: ribbon })).toThrow();
  expect(() => build({ context: ribbon[0].items })).toThrow();
  const model = build({});
  command.choices[0].label = "mutated";
  const item = model.items("ribbon")[0];
  expect(item.choices?.[0].label).toBe("A4");
  expect(Object.isFrozen(item.choices)).toBe(true);
  expect(Object.isFrozen(item.choices?.[0])).toBe(true);
  model.dispose();
  p.dispose();
});
it("rechecks the opening snapshot and choice before invoking a host", async () => {
  const p = setup(),
    command = paper(),
    model = createWorksheetMenus(p, {}, { ribbon, commands: [command] });
  const run = (key: string, snapshot = p.getSnapshot()) =>
    model.run(command.id, "ribbon", { key, snapshot });
  const stale = p.getSnapshot();
  p.move(1, 0, false);
  await expect(run("letter", stale)).rejects.toThrow();
  await expect(run("other")).rejects.toThrow();
  await expect(model.run(command.id, "ribbon")).rejects.toThrow();
  await expect(
    model.run("first", "bar", { key: "a4", snapshot: p.getSnapshot() }),
  ).rejects.toThrow();
  p.draft("pending");
  await expect(run("letter")).rejects.toThrow();
  p.cancel();
  const pending = run("letter");
  await expect(run("letter")).rejects.toThrow();
  await pending;
  expect(command.choose).toHaveBeenCalledWith(
    expect.objectContaining({
      choice: "letter",
      presenter: p,
      snapshot: p.getSnapshot(),
      origin: "ribbon",
    }),
  );
  model.dispose();
  await expect(run("letter")).rejects.toThrow();
  expect(command.choose).toHaveBeenCalledTimes(1);
  p.dispose();
});
it("reports current, mixed and unset and fails closed on invalid host results", () => {
  const p = setup();
  let selected: unknown = "a4";
  const command = {
    ...paper(),
    current: () => {
      if (selected === null) throw Error();
      return selected as string;
    },
  };
  const m = createWorksheetMenus(p, {}, { ribbon, commands: [command] });
  const current = () => m.items("ribbon")[0].current;
  expect(current()).toBe("a4");
  selected = undefined;
  expect(current()).toBeUndefined();
  for (selected of ["mixed", "b5", null, Promise.reject(Error("async"))])
    expect(current()).toBe("mixed");
  m.dispose();
  p.dispose();
});
it("opts only named bar navigation into retained draft and paste review sessions", async () => {
  const p = setup(),
    run = vi.fn();
  const navigation = {
    id: "app:index",
    label: "All playgrounds",
    run,
    whileEditing: true,
  };
  const bar = [{ label: "File", items: ["app:index", "app:new", "copy"] }];
  const model = createWorksheetMenus(
    p,
    {},
    {
      bar,
      ribbon: bar,
      context: bar[0].items,
      commands: [navigation, { id: "app:new", label: "New", run }],
    },
  );
  for (const mode of ["edit", "review"]) {
    if (mode === "edit") p.draft("pending");
    else p.previewPaste("Review");
    const before = p.getSnapshot();
    expect(model.items("bar").map((item) => item.disabled)).toEqual([
      false,
      true,
      true,
    ]);
    await model.run("app:index", "bar");
    await expect(model.run("app:index", "ribbon")).rejects.toThrow();
    await expect(model.run("app:index", "context")).rejects.toThrow();
    await expect(model.run("app:new", "bar")).rejects.toThrow();
    expect(p.getSnapshot()).toBe(before);
    p.cancel();
  }
  expect(run).toHaveBeenCalledTimes(2);
  expect(() =>
    createWorksheetMenus(
      p,
      {},
      { commands: [{ ...navigation, whileEditing: "yes" as unknown as true }] },
    ),
  ).toThrow();
  model.dispose();
  p.dispose();
});

it("offers the concrete keyboard shortcut and explains the fallback format after a blocked copy", async () => {
  const p = setup();
  const menu = createWorksheetMenus(p, {});
  for (const command of ["copy", "copyCsv"]) {
    await expect(menu.run(command, "bar")).rejects.toThrow(
      /Ctrl\+C.*⌘C.*plain text/,
    );
  }
  expect(p.getSnapshot().revision).toBe(0);
  menu.dispose();
  p.dispose();
});

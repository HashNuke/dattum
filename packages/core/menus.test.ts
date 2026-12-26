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

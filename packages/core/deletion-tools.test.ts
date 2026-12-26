import { it, expect, vi } from "vitest";
import {
  createAuthoredWorkbook,
  createWorkbook,
  createWorkbookPresenter,
  createWorksheetMenus,
  deletionTools,
  readStoredCell,
  type DeletionSummary,
} from "./src/index.js";
function fixture(
  confirm: (info: DeletionSummary) => boolean | Promise<boolean>,
) {
  const { editor, entry } = createAuthoredWorkbook({
    source: "new",
    formulas: true,
    workbook: createWorkbook([
      {
        id: "s",
        name: "Sales",
        cells: [
          { row: 0, column: 0, value: 1 },
          { row: 1, column: 0, value: 2 },
          { row: 2, column: 0, value: 3 },
          { row: 0, column: 1, value: { formula: "A2+1" } },
        ],
      },
    ]),
  });
  const p = createWorkbookPresenter(editor, { entry });
  const tools = deletionTools({ confirm });
  const menu = createWorksheetMenus(
    p,
    {},
    {
      bar: [tools.group],
      context: tools.group.items,
      commands: tools.commands,
    },
  );
  const remove = () => menu.run("deleteRows", "context");
  p.select({ row: 1, column: 1 });
  return {
    editor,
    p,
    menu,
    remove,
    read: () =>
      readStoredCell(editor.getWorkbook().sheets[0], { row: 1, column: 0 }),
  };
}
it("requires a real confirmation and deletes a whole row in one undo", async () => {
  const confirm = vi
    .fn()
    .mockReturnValueOnce(false)
    .mockReturnValueOnce("yes")
    .mockResolvedValueOnce(true);
  const { remove, read, editor, p, menu } = fixture(confirm);
  await remove();
  expect(read()).toBe(2);
  expect(confirm).toHaveBeenCalledWith(
    expect.objectContaining({
      sheetName: "Sales",
      start: 1,
      count: 1,
      axis: "row",
      removed: 1,
      outside: 1,
      brokenFormulas: 1,
    }),
  );
  await remove();
  expect(read()).toBe(2);
  await remove();
  expect(read()).toBe(3);
  expect(editor.history().undo).toBe(1);
  p.undo();
  expect(read()).toBe(2);
  p.selectColumn(1);
  expect(
    menu
      .items("context")
      .filter((item) => !item.disabled)
      .map((item) => item.label),
  ).toEqual(["Delete columns"]);
  confirm.mockResolvedValueOnce(true);
  await menu.run("deleteColumns", "bar");
  expect(editor.getWorkbook().sheets[0].columns).toBe(1);
  p.undo();
  expect(editor.getWorkbook().sheets[0].columns).toBe(2);
});
it("never asks for a decision when the edit is blocked or cannot change the document", async () => {
  const confirm = vi.fn(() => true);
  const { editor, p, menu, remove } = fixture(confirm);
  p.selectRow(55);
  await remove();
  expect(confirm).not.toHaveBeenCalled();
  p.selectRow(1);
  await expect(menu.run("deleteColumns", "bar")).rejects.toThrow(
    /unavailable/i,
  );
  p.select({ row: 1, column: 0 });
  editor.applyLayout(0, [
    { kind: "merge", sheetId: "s", row: 1, column: 3, rows: 2, columns: 2 },
  ]);
  await expect(remove()).rejects.toThrow(/merge/i);
  expect(confirm).not.toHaveBeenCalled();
});
it("rejects superseded approvals and releases decisions on callback errors", async () => {
  const confirm = vi.fn().mockRejectedValueOnce(Error("Dismissed"));
  const { remove, read, p } = fixture(confirm);
  await expect(remove()).rejects.toThrow(/dismissed/i);
  let accept!: (ok: boolean) => void;
  confirm.mockImplementationOnce(
    () =>
      new Promise((resolve) => {
        accept = resolve;
      }),
  );
  const waiting = remove();
  await expect(remove()).rejects.toThrow(/unavailable/i);
  p.select({ row: 2, column: 0 });
  accept(true);
  await expect(waiting).rejects.toThrow(/changed/i);
  expect(read()).toBe(2);
  confirm.mockReturnValueOnce(true);
  await remove();
  expect(read()).toBe(2);
});
it("invalidates confirmation after menu disposal, including during validation", async () => {
  for (const during of ["review", "dialog", "commit"]) {
    const confirm = vi.fn(async () => true);
    const { menu, editor, remove, read } = fixture(confirm);
    if (during === "review")
      editor.registerValidator(() => {
        menu.dispose();
        return [];
      });
    if (during === "commit")
      confirm.mockImplementationOnce(async () => {
        editor.registerValidator(() => {
          menu.dispose();
          return [];
        });
        return true;
      });
    const result = remove();
    if (during === "dialog") menu.dispose();
    await expect(result).rejects.toThrow(/expired|closed|changed/i);
    if (during === "review") expect(confirm).not.toHaveBeenCalled();
    expect(read()).toBe(2);
    expect(editor.getChangeRevision()).toBe(0);
  }
});

import { expect, it } from "vitest";
import {
  createWorkbook,
  createWorkbookEditor,
  createWorkbookAuthority,
  createReplica,
  type Workbook,
} from "./src/index.js";

const book = createWorkbook([
  { id: "s", name: "Sales" },
  { id: "t", name: "Totals" },
]);
const sourceHiddenSheets = { hidden: 1, veryHidden: 0 };
const marked = { ...book, sourceHiddenSheets };
const edit = { sheetId: "s", row: 0, column: 0, value: 1 };

it("retains detached original counts through restore, edit, history and transfer", () => {
  expect(book).not.toHaveProperty("sourceHiddenSheets");
  for (const data of [
    structuredClone(marked),
    JSON.parse(JSON.stringify(marked)),
  ]) {
    const editor = createWorkbookEditor(data);
    data.sourceHiddenSheets.hidden = 0;
    const source = editor.getWorkbook().sourceHiddenSheets;
    expect(source).toStrictEqual(sourceHiddenSheets);
    expect(Object.isFrozen(source)).toBe(true);
    editor.apply(0, [edit]);
    expect(editor.getWorkbook().sourceHiddenSheets).toBe(source);
    editor.undo();
    expect(editor.getWorkbook().sourceHiddenSheets).toBe(source);
    editor.redo();
    expect(
      createWorkbookEditor(structuredClone(editor.getWorkbook())).getWorkbook()
        .sourceHiddenSheets,
    ).toStrictEqual(source);
  }
});

it("validates the original counts against the full roster without storing extra fields", () => {
  for (const evidence of [
    null,
    false,
    {},
    { hidden: 0, veryHidden: 0 },
    { hidden: -1, veryHidden: 1 },
    { hidden: 1.5, veryHidden: 0 },
    { hidden: 0, veryHidden: NaN },
    { hidden: 1, veryHidden: 1 },
    { hidden: 0, veryHidden: 3 },
    { hidden: 1, veryHidden: "0" },
  ]) {
    expect(() =>
      createWorkbookEditor({
        ...book,
        sourceHiddenSheets: evidence,
      } as Workbook),
    ).toThrow();
  }
  let reads = 0;
  const snapshot = createWorkbookEditor({
    ...book,
    get sourceHiddenSheets() {
      reads++;
      return { hidden: 1, veryHidden: 0, label: "secret" };
    },
  }).getWorkbook();
  expect(reads).toBe(1);
  expect(snapshot.sourceHiddenSheets).toStrictEqual(sourceHiddenSheets);
});

it("refuses a previously hidden source at all v1 room boundaries, even after showing every sheet", () => {
  const room = {
    version: 1,
    document: "q4",
    epoch: "one",
    engine: "dattum-1",
  } as const;
  const actor = { participant: "Sam", session: "browser" };
  const peer = createReplica(room, actor, { room, workbook: book });
  const before = peer.save();
  const owned = createWorkbookEditor(marked).getWorkbook();
  for (const workbook of [owned, structuredClone(owned)]) {
    expect(() => createWorkbookAuthority(room, workbook, () => true)).toThrow();
    expect(() => createReplica(room, actor, { room, workbook })).toThrow();
    expect(() => peer.sync({ room, workbook })).toThrow();
    expect(() => peer.propose(edit, 2, workbook)).toThrow();
    expect(peer.save()).toEqual(before);
  }
});

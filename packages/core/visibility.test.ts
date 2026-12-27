import { expect, it } from "vitest";
import {
  createWorkbook,
  createWorkbookEditor,
  visibleSheets,
  type SheetVisibility,
  type Workbook,
} from "./src/index.js";

const first = { id: "61", name: "Rates" };
const shown = { id: "7", name: "Orders" };
const hidden = { ...first, visibility: "hidden" } as const;
const internal = {
  id: "99",
  name: "Internal",
  visibility: "veryHidden",
} as const;
const catalog = { id: "13", name: "Catalog", visibility: "visible" } as const;

it("keeps every worksheet in file order and projects only visible worksheet identities", () => {
  const book = createWorkbook([hidden, shown, internal, catalog]);
  expect(book.sheets.map((s) => s.visibility)).toEqual([
    "hidden",
    undefined,
    "veryHidden",
    undefined,
  ]);
  expect(visibleSheets(book)).toEqual([book.sheets[1], book.sheets[3]]);
  expect(visibleSheets(book)[0]).toBe(book.sheets[1]);
  expect(JSON.stringify(createWorkbook([catalog]))).toBe(
    JSON.stringify(createWorkbook([{ id: "13", name: "Catalog" }])),
  );
  expect(createWorkbookEditor(book).getWorkbook()).toBe(book);
  for (const snapshot of [
    structuredClone(book),
    JSON.parse(JSON.stringify(book)),
  ]) {
    const restored = createWorkbookEditor(snapshot).getWorkbook();
    snapshot.sheets[0].visibility = "visible";
    expect(restored).toStrictEqual(book);
    expect(Object.isFrozen(restored.sheets[0])).toBe(true);
    expect(visibleSheets(restored)).toEqual([
      restored.sheets[1],
      restored.sheets[3],
    ]);
  }
});

it("normalizes explicit visible on restoration and reads each visibility only once", () => {
  let reads = 0;
  const book = createWorkbook([
    {
      ...first,
      get visibility(): SheetVisibility {
        return ++reads === 1 ? "hidden" : "visible";
      },
    },
    shown,
  ]);
  expect(reads).toBe(1);
  const copy = structuredClone(book);
  const restored = createWorkbookEditor({
    ...copy,
    sheets: [copy.sheets[0], { ...copy.sheets[1], visibility: "visible" }],
  }).getWorkbook();
  expect(restored).toStrictEqual(book);
  expect(visibleSheets(restored)).toEqual([book.sheets[1]]);
});

it.each([
  "",
  "Hidden",
  "VERYHIDDEN",
  " visible",
  "hide",
  null,
  0,
  true,
  {},
  ["hidden"],
])("rejects an invalid worksheet state on input and recovery %#", (value) => {
  const visibility = value as SheetVisibility;
  expect(() => createWorkbook([{ ...first, visibility }, shown])).toThrow(
    /visibility/i,
  );
  const book = createWorkbook([first, shown]);
  const snapshot: Workbook = {
    ...book,
    sheets: [book.sheets[0], { ...book.sheets[1], visibility }],
  };
  expect(() => createWorkbookEditor(snapshot)).toThrow(/visibility/i);
});

it("rejects all-hidden rosters on input and restoration", () => {
  expect(() => createWorkbook([hidden, internal])).toThrow(/visible/i);
  const book = createWorkbook([first]);
  expect(() =>
    createWorkbookEditor({
      ...book,
      sheets: [{ ...book.sheets[0], visibility: "veryHidden" }],
    }),
  ).toThrow(/visible/i);
});

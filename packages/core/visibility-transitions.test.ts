import { checkVisibility } from "./src/visibility-policy.js";
import { expect, it } from "vitest";
import { createWorkbook, type SheetDelta } from "./src/index.js";
import { sheetObservers } from "./src/sheet-creation.js";

const book = createWorkbook([
  { id: "a", name: "Sales" },
  { id: "b", name: "Stock", visibility: "hidden" },
  { id: "c", name: "Admin", visibility: "veryHidden" },
]);
const show = {
  action: "visibility",
  id: "b",
  name: "Stock",
  index: 1,
  previous: "hidden",
  value: "visible",
} as const;

it.each([
  { id: "missing" },
  { id: "a" },
  { name: "Replaced" },
  { index: -1 },
  { index: 2 },
  { previous: "visible", value: "hidden" },
  { value: "hidden" },
  { id: "c", name: "Admin", index: 2 },
  { previous: "veryHidden", index: 2, id: "c", name: "Admin" },
  { value: "veryHidden" },
  { value: null },
  { value: "other" },
])(
  "rejects a stale or invalid visibility transition before modifying the roster %#",
  (delta) => {
    const sheets = [...book.sheets];
    expect(() =>
      sheetObservers().apply(sheets, { ...show, ...delta } as SheetDelta),
    ).toThrow(expect.objectContaining({ code: "unavailable" }));
    expect(sheets).toStrictEqual(book.sheets);
  },
);

it("refuses to hide the last visible sheet before publishing or changing any tab", () => {
  const sheets = [...book.sheets];
  expect(() =>
    sheetObservers().apply(sheets, {
      action: "visibility",
      id: "a",
      name: "Sales",
      index: 0,
      previous: "visible",
      value: "hidden",
    }),
  ).toThrow(expect.objectContaining({ code: "last-visible" }));
  expect(sheets).toStrictEqual(book.sheets);
});

it("chooses the nearest visible neighbor in physical order only for hide", () => {
  const roster = createWorkbook([
    ...book.sheets,
    { id: "d", name: "D" },
    { id: "e", name: "E" },
  ]).sheets;
  const hide = (index: number) =>
    checkVisibility(roster, {
      action: "visibility",
      id: roster[index].id,
      name: roster[index].name,
      index,
      previous: "visible",
      value: "hidden",
    });
  expect(hide(3)).toBe("a");
  expect(hide(4)).toBe("d");
  expect(hide(0)).toBe("d");
  expect(checkVisibility(roster, show)).toBeUndefined();
});

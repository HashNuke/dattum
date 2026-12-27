import { workbookEditor, type EntryActions } from "./src/transactions.js";
import { sheetCreation, sheetObservers } from "./src/sheet-creation.js";
import {
  createAuthoredWorkbook,
  createWorkbook,
  type Workbook,
} from "./src/index.js";
import { visibilityActions } from "./src/sheet-visibility.js";

export function visibilitySession(
  workbook: Workbook = createWorkbook([
    { id: "a", name: "Sales", cells: [{ row: 0, column: 0, value: 1 }] },
    { id: "b", name: "Inventory" },
    { id: "c", name: "Tax Rates", visibility: "hidden" },
    { id: "d", name: "Tax  Rates", visibility: "hidden" },
    { id: "e", name: "Internal", visibility: "veryHidden" },
  ]),
  mode: "author" | "restore" = "author",
) {
  if (mode === "author")
    return createAuthoredWorkbook({
      source: "new",
      workbook,
      visibility: true,
      sheets: true,
    });
  const roster = sheetObservers();
  let commit!: EntryActions["appendSheet"];
  const editor = workbookEditor(
    workbook,
    (_references, _proposals, prepare, publish) => {
      commit = (base, delta) =>
        publish(
          prepare(
            base,
            [],
            "history",
            undefined,
            undefined,
            undefined,
            undefined,
            delta,
          ),
          "apply",
        );
    },
    roster,
  );
  const visibility = visibilityActions(editor, commit, roster, mode);
  return {
    editor,
    visibility,
    sheets: sheetCreation(editor, commit, roster),
  };
}

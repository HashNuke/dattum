import type { WorksheetMenuOptions, createWorksheetToolbar } from "@dattam/dom";
import { navigate } from "./Contents";
import type { Workspace, WorkspaceDocument } from "./workspace";
import {
  cellTools,
  deletionTools,
  type DeletionOptions,
  insertionTools,
  fontTools,
  formulaTools,
  numberTools,
  viewTools,
  worksheetMenus,
  type TraceDirection,
} from "@dattam/core";
import { save } from "./save";

export type WorksheetTool =
  TraceDirection | "list" | "createTable" | "tables" | "pivot";

/** The example host adds a download and formatting to the built-in Edit and Go to menus. */
export function sheetMenus(
  signal: AbortSignal,
  toolbar: ReturnType<typeof createWorksheetToolbar>,
  store: Workspace,
  doc: WorkspaceDocument,
  documents: readonly WorkspaceDocument[],
  confirm: DeletionOptions["confirm"],
  showSteps: () => void,
  tool: (kind: WorksheetTool) => void,
): WorksheetMenuOptions {
  const cells = cellTools(),
    inserts = insertionTools(),
    deletions = deletionTools({ confirm }),
    fonts = fontTools({ repeatColors: true }),
    numbers = numberTools(),
    view = viewTools(doc.presenter),
    formulas = formulaTools();
  const books = documents
    .filter((book) => book !== doc)
    .map((book) => ({
      id: "book:" + book.id,
      label: "Switch to " + book.name,
      whileEditing: true,
      run: () => store.switchTo(book.id),
    }));
  return {
    toolbar,
    ribbon: [
      { label: "History", items: ["undo", "redo"] },
      fonts.ribbon[0],
      numbers.group,
      fonts.ribbon[1],
      fonts.ribbon[2],
      formulas.group,
      {
        label: "Editing",
        items: ["mergeCells", "unmergeCells", "clearContents", "clearStyle"],
      },
    ],
    bar: [
      {
        label: "File",
        items: [
          "sheet:new",
          "sheet:download",
          ...(doc.id === 0 ? [] : ["sheet:close"]),
          null,
          ...books.map((book) => book.id),
          "app:home",
        ],
      },
      {
        ...worksheetMenus.bar[0],
        items: [
          ...worksheetMenus.bar[0].items,
          null,
          ...cells.group.items,
          null,
          ...deletions.group.items,
        ],
      },
      {
        ...toolbar.group,
        items: [...toolbar.group.items, null, ...view.group.items],
      },
      inserts.group,
      {
        ...formulas.group,
        items: [
          ...formulas.group.items,
          null,
          "trace:precedents",
          "trace:dependents",
        ],
      },
      {
        label: "Data",
        items: [
          "data:list",
          null,
          "data:createTable",
          "data:tables",
          "data:pivot",
        ],
      },
      {
        ...worksheetMenus.bar[1],
        items: [...worksheetMenus.bar[1].items, null, "app:steps"],
      },
    ],
    context: [
      ...worksheetMenus.context,
      null,
      "clearContents",
      null,
      ...inserts.group.items,
      null,
      ...deletions.group.items,
    ],
    commands: [
      ...books,
      ...cells.commands,
      ...inserts.commands,
      ...deletions.commands,
      ...toolbar.commands,
      ...view.commands,
      {
        id: "data:createTable",
        label: "Create table",
        run: () => tool("createTable"),
      },
      { id: "data:pivot", label: "Pivot table", run: () => tool("pivot") },
      { id: "data:tables", label: "Tables", run: () => tool("tables") },
      { id: "data:list", label: "Sort and filter", run: () => tool("list") },
      {
        id: "trace:precedents",
        label: "Trace Precedents",
        run: () => tool("precedents"),
      },
      {
        id: "trace:dependents",
        label: "Trace Dependents",
        run: () => tool("dependents"),
      },
      {
        id: "app:home",
        label: "All playgrounds",
        whileEditing: true,
        run: () => navigate("/"),
      },
      { id: "app:steps", label: "Show steps", run: showSteps },
      ...fonts.commands,
      ...numbers.commands,
      ...formulas.commands,
      { id: "sheet:new", label: "New blank workbook", run: store.newBlank },
      {
        id: "sheet:close",
        label: "Close workbook",
        run({ snapshot }) {
          if (
            window.confirm(
              "Close " +
                doc.name +
                " and discard this tab’s copy? Download an XLSX first to keep your work.",
            )
          )
            store.close(doc.id, snapshot);
        },
      },
      {
        id: "sheet:download",
        label: "Download XLSX",
        async run({ snapshot }) {
          const { exportXlsx } = await import("@dattam/xlsx");
          const bytes = await exportXlsx(snapshot.book, {
            mode: "formatted",
            source: "new",
            blocked: [],
            signal,
          });
          if (!signal.aborted) save(bytes, "Spreadsheet.xlsx");
        },
      },
    ],
  };
}

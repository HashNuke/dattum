import { navigate } from "./Contents";
import type { Workspace, WorkspaceDocument } from "./workspace";
import {
  fontTools,
  formulaTools,
  numberTools,
  worksheetMenus,
  type WorksheetMenuConfig,
  type TraceDirection,
} from "@dattam/core";
import { save } from "./save";

export type WorksheetTool =
  TraceDirection | "list" | "createTable" | "tables" | "pivot";

/** The example host adds a download and formatting to the built-in Edit and Go to menus. */
export function sheetMenus(
  signal: AbortSignal,
  store: Workspace,
  doc: WorkspaceDocument,
  documents: readonly WorkspaceDocument[],
  showSteps: () => void,
  tool: (kind: WorksheetTool) => void,
): WorksheetMenuConfig {
  const fonts = fontTools(),
    numbers = numberTools(),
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
    ribbon: [
      ...fonts.ribbon.slice(0, 3),
      numbers.group,
      formulas.group,
      fonts.ribbon[3],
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
      worksheetMenus.bar[0],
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
    context: worksheetMenus.context,
    commands: [
      ...books,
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

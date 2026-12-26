import type { Workspace, WorkspaceDocument } from "./workspace";
import {
  fontTools,
  formulaTools,
  numberTools,
  worksheetMenus,
  type WorksheetMenuConfig,
} from "@dattam/core";
import { save } from "./save";

/** The example host adds a download and formatting to the built-in Edit and Go to menus. */
export function sheetMenus(
  signal: AbortSignal,
  store: Workspace,
  doc: WorkspaceDocument,
): WorksheetMenuConfig {
  const fonts = fontTools(),
    numbers = numberTools(),
    formulas = formulaTools();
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
        ],
      },
      worksheetMenus.bar[0],
      formulas.group,
      worksheetMenus.bar[1],
    ],
    context: worksheetMenus.context,
    commands: [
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

import { worksheetMenus, type WorksheetMenuConfig } from "@dattam/core";
import { save } from "./save";

/** The example host adds a download and formatting to the built-in Edit and Go to menus. */
export function sheetMenus(signal: AbortSignal): WorksheetMenuConfig {
  return {
    ribbon: true,
    bar: [
      { label: "File", items: ["sheet:download"] },
      worksheetMenus.bar[0],
      worksheetMenus.bar[1],
    ],
    context: worksheetMenus.context,
    commands: [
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

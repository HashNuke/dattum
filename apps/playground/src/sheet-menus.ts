import {
  worksheetMenus,
  type WorksheetMenuConfig,
  type WorkbookEditor,
} from "@dattam/core";
import { save } from "./save";

/** The example host adds a download and formatting to the built-in Edit and Go to menus. */
export function sheetMenus(
  editor: WorkbookEditor,
  signal: AbortSignal,
): WorksheetMenuConfig {
  return {
    bar: [
      { label: "File", items: ["sheet:download"] },
      worksheetMenus.bar[0],
      { label: "Format", items: ["sheet:bold", "sheet:clear"] },
      worksheetMenus.bar[1],
    ],
    context: [...worksheetMenus.context, null, "sheet:bold", "sheet:clear"],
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
      {
        id: "sheet:bold",
        label: "Bold",
        run({ snapshot }) {
          editor.applyFormats(snapshot.revision, [
            {
              ...snapshot.formatRange,
              sheetId: snapshot.sheetId,
              appearance: { bold: true },
            },
          ]);
        },
      },
      {
        id: "sheet:clear",
        label: "Clear formatting",
        run({ snapshot }) {
          editor.applyFormats(snapshot.revision, [
            {
              ...snapshot.formatRange,
              sheetId: snapshot.sheetId,
              appearance: null,
            },
          ]);
        },
      },
    ],
  };
}

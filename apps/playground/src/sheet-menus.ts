import type { XlsxDialect } from "@dattum/xlsx";
import type { WorksheetMenuOptions, createWorksheetToolbar } from "@dattum/dom";
import { fileMenu } from "./worksheet-files";
import type {
  AuthoredDocument,
  Workspace,
  WorkspaceDocument,
} from "./workspace";
import {
  cellTools,
  deletionTools,
  type DeletionSummary,
  type MergeSummary,
  type Feedback,
  reviewedMerge,
  insertionTools,
  fontTools,
  formulaTools,
  numberTools,
  visibleSheets,
  viewTools,
  worksheetMenus,
  type MenuCommand,
  type SheetVisibilityCommands,
  type TraceDirection,
} from "@dattum/core";
import { confirmDeletion } from "./DeletionEffects";
import { save } from "./save";

export type WorksheetTool =
  | TraceDirection
  | "conditions"
  | "changes"
  | "copy"
  | "list"
  | "createTable"
  | "tables"
  | "pivot";

/** The example host adds a download and formatting to the built-in Edit and Go to menus. */
export function sheetMenus(
  signal: AbortSignal,
  toolbar: ReturnType<typeof createWorksheetToolbar>,
  store: Workspace,
  doc: AuthoredDocument,
  documents: readonly WorkspaceDocument[],
  pick: () => void,
  feedback: Feedback<DeletionSummary | MergeSummary>,
  addSheet: MenuCommand,
  showSteps: () => void,
  goTo: () => void,
  tool: (kind: WorksheetTool) => void,
  visibility?: SheetVisibilityCommands,
): WorksheetMenuOptions {
  const tabs = visibility?.hide ? [visibility.hide, visibility.show] : [];
  const cells = cellTools({
      merge: reviewedMerge({ feedback, deadlines: doc.deadlines }),
    }),
    inserts = insertionTools(),
    deletions = deletionTools({ confirm: confirmDeletion(feedback) }),
    fonts = fontTools({ repeatColors: true }),
    numbers = numberTools(),
    view = viewTools(doc.presenter),
    formulas = formulaTools();
  // Report errors from either command surface in the same live region.
  function report(command: MenuCommand): MenuCommand {
    return {
      ...command,
      async run(context) {
        try {
          await command.run(context);
        } catch (error) {
          if (context.closed?.()) return;
          const warning =
            command.id === "autoSum" &&
            error instanceof Error &&
            Object.getOwnPropertyDescriptor(error, "severity")?.value ===
              "warning";
          if (warning && context.presenter.getSnapshot() !== context.snapshot)
            return;
          feedback.notify({
            severity: warning ? "warning" : "error",
            summary:
              error instanceof Error
                ? error.message
                : "This edit could not be applied.",
          });
        }
      },
    };
  }
  // Let the codec check the captured revision, including native object support.
  // Both actions share the same errors and never retry with a different dialect.
  function download(dialect: XlsxDialect): MenuCommand {
    const strict = dialect === "strict";
    return {
      id: strict ? "sheet:downloadStrict" : "sheet:download",
      label: strict ? "Download Strict XLSX" : "Download XLSX",
      async run({ snapshot, closed }) {
        // A tab switch leaves the captured workbook intact. An edit or
        // Undo can remove the chosen sheet while the codec is loading.
        function current() {
          if (signal.aborted || closed?.() || doc.presenter.isDisposed())
            return false;
          if (
            doc.editor.getChangeRevision() === snapshot.revision &&
            doc.editor.getWorkbook() === snapshot.book &&
            doc.presenter.getSnapshot().mode === "navigate"
          )
            return true;
          feedback.notify({
            severity: "warning",
            summary:
              "Workbook changed. Check the active sheet and download again.",
          });
          return false;
        }
        if (
          visibleSheets(snapshot.book).length !== snapshot.book.sheets.length
        ) {
          if (current())
            feedback.notify({
              severity: "warning",
              summary:
                "Show all hidden sheets or undo Hide before downloading a copy.",
            });
          return;
        }
        const { exportXlsx } = await import("./workbook-codec.js");
        if (!current()) return;
        const bytes = await exportXlsx(snapshot.book, {
          mode: "formatted",
          source: "new",
          activeSheetId: snapshot.sheetId,
          blocked: [],
          dialect,
          signal,
        });
        if (current())
          save(bytes, strict ? "Spreadsheet-strict.xlsx" : "Spreadsheet.xlsx");
      },
    };
  }
  const files = fileMenu(
    store,
    doc,
    documents,
    pick,
    download("transitional"),
    download("strict"),
  );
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
      files.group,
      {
        ...worksheetMenus.bar[0],
        items: [
          ...worksheetMenus.bar[0].items,
          "sheet:copyOptions",
          "sheet:changes",
          null,
          ...cells.group.items,
          null,
          ...deletions.group.items,
        ],
      },
      {
        ...toolbar.group,
        items: [
          ...toolbar.group.items,
          null,
          ...view.group.items,
          ...(tabs.length ? [null, ...tabs.map((command) => command.id)] : []),
        ],
      },
      { ...inserts.group, items: [...inserts.group.items, null, addSheet.id] },
      {
        label: "Format",
        items: [
          "bold",
          "italic",
          "underline",
          null,
          "currency",
          "percent",
          "groupDigits",
          null,
          "mergeCells",
          "unmergeCells",
          null,
          "format:conditions",
          "clearStyle",
        ],
      },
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
        items: [...worksheetMenus.bar[1].items, "app:goto", null, "app:steps"],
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
      ...files.commands,
      {
        id: "format:conditions",
        label: "Conditional formatting",
        enabled: ({ snapshot }) => snapshot.canEditFormulas,
        run: () => tool("conditions"),
      },
      {
        id: "sheet:copyOptions",
        label: "Copy options",
        run: () => tool("copy"),
      },
      {
        id: "sheet:changes",
        label: "Review changes",
        run: () => tool("changes"),
      },
      ...cells.commands.map(report),
      ...inserts.commands,
      report(addSheet),
      ...deletions.commands.map(report),
      ...toolbar.commands,
      ...view.commands,
      ...tabs.map(report),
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
      { id: "app:goto", label: "Go to cell", run: goTo },
      { id: "app:steps", label: "Show steps", run: showSteps },
      ...fonts.commands,
      ...numbers.commands,
      ...formulas.commands.map(report),
    ],
  };
}

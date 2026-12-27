import type { MenuCommand, MenuGroup } from "@dattum/core";
import { navigate } from "./Contents";
import type { Workspace, WorkspaceDocument } from "./workspace";

/** The active document supplies its own output commands. An import can
 * retain the original or opt into data loss, never use the fresh writer. */
export function fileMenu(
  store: Workspace,
  doc: WorkspaceDocument,
  documents: readonly WorkspaceDocument[],
  pick: () => void,
  ...outputs: [MenuCommand, ...MenuCommand[]]
): { group: MenuGroup; commands: MenuCommand[] } {
  const books = documents
    .filter((book) => book !== doc)
    .map((book) => ({
      id: "book:" + book.id,
      label: "Switch to " + book.name,
      whileEditing: true,
      run: () => store.switchTo(book.id),
    }));
  return {
    group: {
      label: "File",
      items: [
        "sheet:new",
        "sheet:open",
        ...outputs.map((command) => command.id),
        ...(doc.id === 0 ? [] : ["sheet:close"]),
        null,
        ...books.map((book) => book.id),
        "app:demos",
        "app:home",
      ],
    },
    commands: [
      ...books,
      { id: "sheet:new", label: "New blank workbook", run: store.newBlank },
      { id: "sheet:open", label: "Open XLSX", run: pick },
      ...outputs,
      {
        id: "sheet:close",
        label: "Close workbook",
        run({ snapshot }) {
          if (
            window.confirm(
              "Close " + doc.name + " and discard this tab’s changes?",
            )
          )
            store.close(doc.id, snapshot);
        },
      },
      {
        id: "app:demos",
        label: "Developer demos",
        whileEditing: true,
        run: () => navigate("/#developer-demos"),
      },
      {
        id: "app:home",
        label: "All playgrounds",
        whileEditing: true,
        run: () => navigate("/"),
      },
    ],
  };
}

/** Resume the current grid even if its virtual window no longer contains
 * the active address. An existing native editor takes precedence. */
export function focusWorkbook(root: Element, doc: WorkspaceDocument) {
  const list = root.querySelector(".worksheet-list");
  if (list) {
    (
      list.querySelector<HTMLElement>('[aria-label="Edit cell"]') ??
      list.querySelector<HTMLElement>('td[tabindex="0"]') ??
      list.querySelector("button")
    )?.focus({ preventScroll: true });
    return;
  }
  const editing = doc.presenter.getSnapshot().mode === "edit";
  const selector = editing ? "td textarea" : 'td[tabindex="0"]';
  const fallback = editing
    ? ".formula-bar textarea, .dattum-value-bar textarea"
    : ".dattum-viewport";
  (
    root.querySelector<HTMLElement>(selector) ??
    root.querySelector<HTMLElement>(fallback)
  )?.focus({ preventScroll: true });
}

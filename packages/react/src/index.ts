import {
  createContext,
  createElement,
  useContext,
  useLayoutEffect,
  useRef,
  useState,
  useSyncExternalStore,
  type ReactNode,
} from "react";
import {
  createDataGrid,
  createSpreadsheet,
  type Editor,
  type GridPresenter,
  type SpreadsheetConfig,
  type DataGridConfig,
} from "@dattam/core";
import { mountGrid } from "@dattam/dom";

const Context = createContext<Editor | null>(null);
/** Supply a host-owned editor to descendant controls and grids. */
export function DattamProvider({
  editor,
  children,
}: {
  editor: Editor;
  children: ReactNode;
}) {
  return createElement(Context.Provider, { value: editor }, children);
}
/**
 * Read the nearest editor without subscribing to its changes.
 * @throws Error outside a DattamProvider.
 */
export function useEditor() {
  const editor = useContext(Context);
  if (!editor) throw new Error("Missing DattamProvider");
  return editor;
}
/** Subscribe to the current editor snapshot, including selection. Requires a DattamProvider. */
export function useEditorState() {
  const editor = useEditor();
  return useSyncExternalStore(
    editor.subscribe,
    editor.getState,
    editor.getState,
  );
}
/** Mount the shared DOM view inside a DattamProvider. React releases the view on unmount. */
export function Grid({ presenter }: { presenter?: GridPresenter } = {}) {
  const editor = useEditor();
  const host = useRef<HTMLDivElement>(null);
  useLayoutEffect(
    () => mountGrid(host.current!, editor, presenter),
    [editor, presenter],
  );
  return createElement("div", { ref: host, className: "dattam-viewport" });
}
/** Ready-to-use sheet. The initial configuration is read on mount. Import `@dattam/dom/style.css` once. */
export function Spreadsheet({
  initialConfig,
}: {
  initialConfig?: SpreadsheetConfig;
}) {
  const [editor] = useState(() => createSpreadsheet(initialConfig));
  return createElement(DattamProvider, {
    editor,
    children: createElement(Grid),
  });
}
/** Ready-to-use record grid. Remount to replace the initial configuration. */
export function DataGrid({ initialConfig }: { initialConfig: DataGridConfig }) {
  const [editor] = useState(() => createDataGrid(initialConfig));
  return createElement(DattamProvider, {
    editor,
    children: createElement(Grid),
  });
}

import { mountWorksheet, type WorksheetOptions } from "@dattam/dom";
/** Render the shared worksheet controls. The host owns the supplied presenter. */
export function WorksheetGrid({ presenter, rows, columns }: WorksheetOptions) {
  const ref = useRef<HTMLDivElement>(null);
  useLayoutEffect(
    () => mountWorksheet(ref.current!, { presenter, rows, columns }),
    [presenter, rows, columns],
  );
  return createElement("div", { ref });
}

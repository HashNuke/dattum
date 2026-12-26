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
  type SpreadsheetConfig,
  type DataGridConfig,
} from "@dattam/core";
import { mountGrid } from "@dattam/dom";

const Context = createContext<Editor | null>(null);
export function DattamProvider({
  editor,
  children,
}: {
  editor: Editor;
  children: ReactNode;
}) {
  return createElement(Context.Provider, { value: editor }, children);
}
export function useEditor() {
  const editor = useContext(Context);
  if (!editor) throw new Error("Missing DattamProvider");
  return editor;
}
export function useEditorState() {
  const editor = useEditor();
  return useSyncExternalStore(
    editor.subscribe,
    editor.getState,
    editor.getState,
  );
}
export function Grid() {
  const editor = useEditor();
  const host = useRef<HTMLDivElement>(null);
  useLayoutEffect(() => mountGrid(host.current!, editor), [editor]);
  return createElement("div", { ref: host, className: "dattam-viewport" });
}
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
export function DataGrid({ initialConfig }: { initialConfig: DataGridConfig }) {
  const [editor] = useState(() => createDataGrid(initialConfig));
  return createElement(DattamProvider, {
    editor,
    children: createElement(Grid),
  });
}

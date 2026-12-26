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
export function DataGrid({
  initialConfig,
}: {
  initialConfig: DataGridConfig | StrictConfig;
}) {
  return initialConfig.strict
    ? createElement(StrictPreset, { config: initialConfig })
    : createElement(StringPreset, { initialConfig });
}
function StringPreset({ initialConfig }: { initialConfig: DataGridConfig }) {
  const [editor] = useState(() => createDataGrid(initialConfig));
  return createElement(DattamProvider, {
    editor,
    children: createElement(Grid),
  });
}

import {
  mountWorksheet,
  bindWorksheetMenus,
  type WorksheetOptions,
} from "@dattam/dom";
/** Render the shared worksheet controls. The host owns the supplied presenter. */
export function WorksheetGrid({
  presenter,
  rows,
  columns,
  menus,
}: WorksheetOptions) {
  const ref = useRef<HTMLDivElement>(null);
  const bar = useRef<HTMLDivElement>(null);
  useLayoutEffect(
    () => mountWorksheet(ref.current!, { presenter, rows, columns }),
    [presenter, rows, columns],
  );
  const layout = typeof menus === "object" ? menus : undefined;
  const latest = useRef(layout?.commands);
  const binding = useRef<ReturnType<typeof bindWorksheetMenus> | null>(null);
  useLayoutEffect(() => {
    latest.current = layout?.commands;
    binding.current?.refresh();
  });
  // Structural equality keeps an open context menu alive after right-click
  // changes the selection in a subscribed parent. Call current host callbacks.
  const signature = JSON.stringify([
    !!menus,
    layout?.bar,
    layout?.ribbon,
    layout?.context,
    layout?.commands?.map(({ id, label }) => [id, label]),
  ]);
  // Hosts often supply an inline configuration. Rebinding menus must never
  // replace a focused worksheet, its scroll position or a pending cell draft.
  useLayoutEffect(() => {
    if (!menus) return;
    const table = ref.current!.querySelector("table")!;
    binding.current = bindWorksheetMenus(bar.current!, table, presenter, {
      bar: layout?.bar,
      ribbon: layout?.ribbon,
      context: layout?.context,
      commands: layout?.commands?.map(({ id, label }, i) => ({
        id,
        label,
        enabled: (ctx) => {
          const test = latest.current![i].enabled;
          return test === undefined ? true : test(ctx);
        },
        pressed: (ctx) =>
          latest.current![i].pressed?.(ctx) as "mixed" | boolean,
        run: (ctx) => latest.current![i].run(ctx),
      })),
    });
    return () => {
      binding.current?.();
      binding.current = null;
    };
  }, [presenter, rows, columns, signature]);
  return createElement(
    "div",
    null,
    createElement("div", { ref: bar }),
    createElement("div", { ref }),
  );
}

import {
  createRecordPresenter,
  type StrictConfig,
  type RecordPresenter,
} from "@dattam/core";
import { mountRecords } from "@dattam/dom";
/** Render a strict record view with a host-owned presenter. */
export function RecordGrid({ presenter }: { presenter: RecordPresenter }) {
  const ref = useRef<HTMLDivElement>(null);
  useLayoutEffect(() => mountRecords(ref.current!, presenter), [presenter]);
  return createElement("div", { ref });
}
function StrictPreset({ config }: { config: StrictConfig }) {
  const [grid] = useState(() => createDataGrid(config));
  const ref = useRef<HTMLDivElement>(null);
  useLayoutEffect(() => {
    const p = createRecordPresenter(grid);
    const release = mountRecords(ref.current!, p);
    return () => {
      release();
      p.dispose();
    };
  }, [grid]);
  return createElement("div", { ref });
}

import { mountFilterGrid } from "@dattam/dom";
import type { FilterView } from "@dattam/core";
/** Render the same bounded header filters and sidebar as mountFilterGrid. */
export function FilterGrid({ view }: { view: FilterView }) {
  const ref = useRef<HTMLDivElement>(null);
  useLayoutEffect(() => mountFilterGrid(ref.current!, view), [view]);
  return createElement("div", { ref });
}

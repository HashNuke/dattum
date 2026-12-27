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
  defineMenuCommand,
  type MenuContext,
  createSpreadsheet,
  type Editor,
  type GridPresenter,
  type SpreadsheetConfig,
  type DataGridConfig,
} from "@dattum/core";
import { mountGrid, bindSheetStrip, type SheetStripOptions } from "@dattum/dom";

const Context = createContext<Editor | null>(null);
/** Supply a host-owned editor to descendant controls and grids. */
export function DattumProvider({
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
 * @throws Error outside a DattumProvider.
 */
export function useEditor() {
  const editor = useContext(Context);
  if (!editor) throw new Error("Missing DattumProvider");
  return editor;
}
/** Subscribe to the current editor snapshot, including selection. Requires a DattumProvider. */
export function useEditorState() {
  const editor = useEditor();
  return useSyncExternalStore(
    editor.subscribe,
    editor.getState,
    editor.getState,
  );
}
/** Mount the shared DOM view inside a DattumProvider. React releases the view on unmount. */
export function Grid({ presenter }: { presenter?: GridPresenter } = {}) {
  const editor = useEditor();
  const host = useRef<HTMLDivElement>(null);
  useLayoutEffect(
    () => mountGrid(host.current!, editor, presenter),
    [editor, presenter],
  );
  return createElement("div", { ref: host, className: "dattum-viewport" });
}
/** Ready-to-use sheet. The initial configuration is read on mount. Import `@dattum/dom/style.css` once. */
export function Spreadsheet({
  initialConfig,
}: {
  initialConfig?: SpreadsheetConfig;
}) {
  const [editor] = useState(() => createSpreadsheet(initialConfig));
  return createElement(DattumProvider, {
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
  return createElement(DattumProvider, {
    editor,
    children: createElement(Grid),
  });
}

import {
  mountWorksheet,
  bindWorksheetMenus,
  type WorksheetOptions,
} from "@dattum/dom";
/** Render the shared worksheet controls. The host owns the supplied presenter. */
export function WorksheetGrid(options: WorksheetOptions) {
  return createElement(WorksheetSurface, options);
}
// Create the presenter and bind its DOM in the same component. Suspense can
// disconnect and reconnect layout effects without discarding component state.
function WorksheetSurface({
  presenter,
  editor,
  rows,
  columns,
  menus,
  view: bindView,
  highlight,
}: Omit<WorksheetOptions, "presenter"> & {
  presenter?: WorkbookPresenter;
  editor?: WorkbookEditor;
}) {
  const ref = useRef<HTMLDivElement>(null);
  const bar = useRef<HTMLDivElement>(null);
  const active = useRef<WorkbookPresenter | null>(null);
  useLayoutEffect(() => {
    const view = presenter ?? createWorkbookPresenter(editor!);
    active.current = view;
    return () => {
      active.current = null;
      if (!presenter) view.dispose();
    };
  }, [presenter, editor]);
  useLayoutEffect(
    () =>
      mountWorksheet(ref.current!, {
        presenter: active.current!,
        rows,
        columns,
        view: bindView,
        highlight,
      }),
    [presenter, editor, rows, columns, bindView, highlight],
  );
  const layout = typeof menus === "object" ? menus : undefined;
  const commands = layout?.commands?.map(defineMenuCommand);
  const latest = useRef(commands);
  const binding = useRef<ReturnType<typeof bindWorksheetMenus> | null>(null);
  useLayoutEffect(() => {
    latest.current = commands;
    binding.current?.refresh();
  });
  // Structural equality keeps an open context menu alive after right-click
  // changes the selection in a subscribed parent. Call current host callbacks.
  const signature = JSON.stringify([
    !!menus,
    layout?.bar,
    layout?.ribbon,
    layout?.context,
    commands?.map((cmd) => [
      cmd.id,
      cmd.label,
      "choices" in cmd ? cmd.choices : cmd.whileEditing,
    ]),
  ]);
  // Hosts often supply an inline configuration. Rebinding menus must never
  // replace a focused worksheet, its scroll position or a pending cell draft.
  useLayoutEffect(() => {
    if (!menus) return;
    const table = ref.current!.querySelector("table")!;
    binding.current = bindWorksheetMenus(bar.current!, table, active.current!, {
      toolbar: layout?.toolbar,
      bar: layout?.bar,
      ribbon: layout?.ribbon,
      context: layout?.context,
      commands: commands?.map((command, i) => {
        const { id, label } = command;
        const enabled = (ctx: MenuContext) => {
          const test = latest.current![i].enabled;
          return test === undefined ? true : test(ctx);
        };
        // A structural change rebinds this list. Refreshes with the same
        // shape must forward current state and actions through the live ref.
        if ("choices" in command) {
          const currentCommand = () => latest.current![i] as typeof command;
          return {
            id,
            label,
            enabled,
            choices: command.choices,
            current: (ctx) => currentCommand().current(ctx),
            choose: (ctx) => currentCommand().choose(ctx),
          };
        }
        const currentCommand = () => latest.current![i] as typeof command;
        return {
          id,
          label,
          enabled,
          whileEditing: command.whileEditing,
          pressed: (ctx) =>
            currentCommand().pressed?.(ctx) as "mixed" | boolean,
          run: (ctx) => currentCommand().run(ctx),
        };
      }),
    });
    return () => {
      binding.current?.();
      binding.current = null;
    };
  }, [
    presenter,
    editor,
    rows,
    columns,
    bindView,
    highlight,
    signature,
    layout?.toolbar,
  ]);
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
} from "@dattum/core";
import { mountRecords } from "@dattum/dom";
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

import { mountFilterGrid } from "@dattum/dom";
import type { FilterView } from "@dattum/core";
/** Render the same bounded header filters and sidebar as mountFilterGrid. */
export function FilterGrid({ view }: { view: FilterView }) {
  const ref = useRef<HTMLDivElement>(null);
  useLayoutEffect(() => mountFilterGrid(ref.current!, view), [view]);
  return createElement("div", { ref });
}

import {
  createWorkbookPresenter,
  type WorkbookEditor,
  type WorkbookPresenter,
} from "@dattum/core";
/** Ready-to-use worksheet with a Home ribbon and in-cell editing.
 * The caller owns the editor. Replacing it resets selection and any draft.
 * Import @dattum/dom/style.css once. Override menus to customize the ribbon.
 */
export function WorkbookSheet({
  editor,
  rows = 12,
  columns = 8,
  menus = { ribbon: true },
}: {
  editor: WorkbookEditor;
  rows?: number;
  columns?: number;
  menus?: WorksheetOptions["menus"];
}) {
  return createElement(WorksheetSurface, { editor, rows, columns, menus });
}

/** Worksheet actions, scrollable tabs and a searchable modal picker.
 * The strip and All sheets list show only visible worksheets. Supply
 * `options.visibility` from `sheetVisibilityCommands` to offer the separate
 * Hidden sheets chooser and, on authored workbooks, Hide sheet. The caller
 * owns the chooser and should cancel it on teardown.
 * Import `@dattum/dom/sheets.css`. Memoize options to avoid dismissing an
 * open picker on parent renders. The presenter stays owned by the caller.
 * The component releases its listeners and any host hold when unmounted.
 * @example
 * const options = useMemo(() => ({ add: sheetCommand(sheets, presenter) }), [sheets, presenter]);
 * return createElement(SheetStrip, { presenter, options });
 */
export function SheetStrip({
  presenter,
  options,
}: {
  presenter: WorkbookPresenter;
  options?: SheetStripOptions;
}) {
  const host = useRef<HTMLDivElement>(null);
  const binding = useRef<ReturnType<typeof bindSheetStrip> | null>(null);
  useLayoutEffect(() => {
    const next = bindSheetStrip(host.current!, presenter, options);
    binding.current = next;
    return () => {
      binding.current = null;
      next.dispose();
    };
  }, [presenter, options]);
  useLayoutEffect(() => binding.current?.refresh());
  return createElement("div", { ref: host, className: "dattum-sheet-strip" });
}

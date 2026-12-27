import {
  Baseline,
  ChevronUp,
  Eraser,
  Sigma,
  SquareFunction,
  PaintBucket,
  TableCellsMerge,
  TableCellsSplit,
} from "lucide";
import {
  paintColors,
  type MenuCommand,
  type WorkbookPresenter,
} from "@dattam/core";
import { artwork } from "./artwork.js";

/** A single row of tools or a ribbon with group captions. */
export type ToolbarLayout = "compact" | "ribbon";

function checkLayout(layout: ToolbarLayout) {
  if (layout !== "compact" && layout !== "ribbon")
    throw Error("Unknown toolbar layout");
  return layout;
}

// Keep palettes' descriptions and check marks driven by the actual selection.
// The adjacent action shows the last accepted paint, even after undo.
function bindPaints(root: HTMLElement, p: WorkbookPresenter) {
  const paints = paintColors(p);
  const updates: Array<() => void> = [];
  for (const primary of root.querySelectorAll<HTMLButtonElement>(
    'button[data-command="applyFill"],button[data-command="applyTextColor"]',
  )) {
    const fill = primary.dataset.command === "applyFill";
    const key = fill ? "fill" : "color",
      label = primary.title;
    const choice = primary.nextElementSibling;
    const icon = artwork(root.ownerDocument, fill ? PaintBucket : Baseline);
    primary.replaceChildren(icon);
    primary.classList.add("dattam-paint");
    if (
      choice?.matches(
        fill
          ? '[data-command="fillColor"][aria-haspopup]'
          : '[data-command="textColor"][aria-haspopup]',
      )
    ) {
      const trigger = choice as HTMLButtonElement;
      trigger.classList.add("dattam-palette");
      primary.onkeydown = (e) => {
        if (e.key !== "ArrowDown" && e.key !== "ArrowUp") return;
        trigger.focus();
        trigger.onkeydown?.call(trigger, e);
      };
    }
    updates.push(() => {
      const paint = paints.getSnapshot()[key];
      primary.title = label + " · " + paint.label;
      primary.setAttribute("aria-label", primary.title);
      primary.style.setProperty("--swatch", paint.swatch);
    });
  }
  function render() {
    for (const update of updates) update();
  }
  render();
  return paints.subscribe(render);
}

// Keep the cell commands opt-in. The active button dispatches through the
// same menu guards and status region as pointer interaction, even if collapsed.
function bindCellCommands(
  root: HTMLElement,
  grid: HTMLTableElement,
  p: WorkbookPresenter,
) {
  const icons = {
    clearContents: Eraser,
    mergeCells: TableCellsMerge,
    unmergeCells: TableCellsSplit,
  };
  for (const [id, icon] of Object.entries(icons)) {
    for (const button of root.querySelectorAll(
      'button[data-command="' + id + '"]',
    ))
      button.replaceChildren(artwork(root.ownerDocument, icon));
  }
  // Formula and number shortcuts are extensions to Home. Plain menu
  // hosts retain their own visible labels even if their command IDs match.
  for (const [id, icon] of Object.entries({
    autoSum: Sigma,
    showFormulas: SquareFunction,
  })) {
    for (const button of root.querySelectorAll(
      'button[data-command="' + id + '"]:not([aria-haspopup])',
    ))
      button.prepend(artwork(root.ownerDocument, icon));
  }
  for (const [id, symbol] of Object.entries({
    currency: "$",
    percent: "%",
    groupDigits: ",",
  })) {
    for (const button of root.querySelectorAll(
      'button[data-command="' + id + '"]:not([aria-haspopup])',
    ))
      button.textContent = symbol;
  }
  const clear = root.querySelector<HTMLButtonElement>(
    'button[data-command="clearContents"]',
  );
  if (!clear) return;
  clear.setAttribute("aria-keyshortcuts", "Delete");
  function remove(e: KeyboardEvent) {
    const target = e.target as HTMLElement;
    if (
      e.key !== "Delete" ||
      e.defaultPrevented ||
      e.isComposing ||
      e.ctrlKey ||
      e.metaKey ||
      e.altKey ||
      e.shiftKey ||
      !target.matches('td[tabindex="0"]:focus') ||
      target.closest("table") !== grid ||
      target.isContentEditable ||
      target.closest('[contenteditable]:not([contenteditable="false"])') ||
      grid.ownerDocument.getSelection()?.isCollapsed === false ||
      p.getSnapshot().mode !== "navigate" ||
      clear!.ariaDisabled === "true"
    )
      return;
    e.preventDefault();
    clear!.click();
  }
  grid.addEventListener("keydown", remove);
  return () => grid.removeEventListener("keydown", remove);
}

/**
 * Add a switchable presentation to an existing worksheet menu configuration.
 * Supply the result as `menus.toolbar` and import `@dattam/dom/toolbar.css`
 * after the base styles. Defaults to a compact single row. Group order,
 * commands, shortcuts and selection are shared by both layouts.
 * Include the optional View group and commands to let users switch layouts.
 * Reuse the controller across mounts to retain the chosen layout.
 * Including the clearContents command from cellTools() in the ribbon enables
 * Delete on the focused worksheet cell. Native input editing stays unchanged.
 * @example
 * ```ts
 * const toolbar = createWorksheetToolbar();
 * const fonts = fontTools({repeatColors: true});
 * const menus = { toolbar, ribbon: fonts.ribbon, bar: [toolbar.group],
 *   commands: [...fonts.commands, ...toolbar.commands] };
 * // Pass menus to mountWorksheet, WorksheetGrid or WorkbookSheet.
 * ```
 */
export function createWorksheetToolbar({
  layout = "compact",
}: { layout?: ToolbarLayout } = {}) {
  checkLayout(layout);
  const hosts = new Map<HTMLElement, () => void>();
  function setLayout(next: ToolbarLayout) {
    layout = checkLayout(next);
    for (const [host, close] of hosts) {
      close();
      host.dataset.layout = layout;
    }
  }
  function view(id: ToolbarLayout, label: string): MenuCommand {
    return {
      id: "toolbar:" + id,
      label,
      whileEditing: true,
      pressed: () => layout === id,
      run: () => setLayout(id),
    };
  }
  const commands = [
    view("compact", "Compact toolbar"),
    view("ribbon", "Grouped ribbon"),
  ];
  return {
    /** Optional View menu group. Its items can also join a host's existing View menu. */
    group: { label: "View", items: commands.map((c) => c.id) },
    /** Register these two actions with the menu model when including the View group. */
    commands,
    /** Current presentation, independent of worksheet history. */
    getLayout: () => layout,
    /** Change the layout of all attached surfaces without remounting the grid.
     * @throws Error if the requested layout is unsupported. */
    setLayout,
    /** Called by the DOM menu binding. Detach when the associated menus unmount. */
    attach(
      tabs: HTMLElement,
      root: HTMLElement,
      p: WorkbookPresenter,
      close: () => void,
      grid: HTMLTableElement,
    ) {
      const doc = tabs.ownerDocument;
      const container = doc.createElement("div");
      container.className = "dattam-toolbar";
      container.dataset.layout = layout;
      const toggle = tabs.querySelector<HTMLButtonElement>(".dattam-home")!;
      toggle.replaceChildren(artwork(doc, ChevronUp));
      toggle.title = "Show or hide toolbar";
      toggle.setAttribute("aria-label", toggle.title);
      tabs.before(container);
      container.append(tabs, root, toggle);
      hosts.set(container, close);
      const detachCells = bindCellCommands(root, grid, p);
      const stop = bindPaints(root, p);
      const release = keepSelectionVisible(grid);
      return () => {
        release?.disconnect();
        detachCells?.();
        stop();
        hosts.delete(container);
        container.remove();
      };
    },
  };
}

// Expanding the toolbar can cover the bottom row without moving focus.
// Scroll only enough to retain a previously visible cell. A user who has
// scrolled away from the selection should keep their place.
function keepSelectionVisible(grid: HTMLTableElement) {
  const viewport = grid.closest<HTMLElement>(".dattam-viewport");
  const Observer = grid.ownerDocument.defaultView?.ResizeObserver;
  if (!viewport || !Observer) return;
  let height = viewport.clientHeight;
  const observer = new Observer(() => {
    const previous = height;
    height = viewport.clientHeight;
    if (!height || height >= previous) return;
    const cell = grid.querySelector('td[tabindex="0"]');
    if (!cell) return;
    const bottom =
      cell.getBoundingClientRect().bottom -
      viewport.getBoundingClientRect().top;
    if (bottom > height && bottom <= previous + 1)
      viewport.scrollTop += Math.ceil(bottom - height);
  });
  observer.observe(viewport);
  return observer;
}

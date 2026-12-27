import { arrowDelta } from "./keys.js";
import type { WorkbookPresenter } from "@dattum/core";
import { handleLineBreak } from "./newline.js";

// Keep native undo separate for each input while both edit the same draft.
export function bindDraft(field: HTMLTextAreaElement, p: WorkbookPresenter) {
  const input = p.createFormulaInput?.();
  function before() {
    input?.select(field.selectionStart);
  }
  function apply(e?: InputEvent) {
    if (input)
      input.change(
        field.value,
        field.selectionStart,
        e?.inputType,
        e?.isComposing ? undefined : (e?.data ?? undefined),
      );
    else p.draft(field.value);
  }
  field.onbeforeinput = before;
  field.oninput = (e) => apply(e as InputEvent);
  return (e: KeyboardEvent) => {
    // execCommand and setRangeText can both skip beforeinput.
    if (e.key === "Enter") before();
    return handleLineBreak(field, e, apply, p.getSnapshot().multiline);
  };
}

/**
 * Edit a worksheet cell in place using the same draft as the value bar.
 * The renderer must preserve the textarea while its cell remains mounted.
 * A windowed renderer can supply reveal() to scroll after keyboard movement.
 * Use revealEditor to bring a mounted editor clear of sticky headings before focus.
 * Return cleanup for unmount.
 */
export function bindCellEditing(
  grid: HTMLTableElement,
  p: WorkbookPresenter,
  reveal?: () => void,
  fallback?: HTMLTextAreaElement,
  revealEditor?: (cell: HTMLElement) => void,
) {
  const doc = grid.ownerDocument,
    win = doc.defaultView!;
  const events = new win.AbortController(),
    capture = { signal: events.signal, capture: true };
  const inline = doc.createElement("textarea");
  inline.className = "dattam-editor";
  inline.ariaLabel = "Edit cell";
  inline.rows = 1;
  // Other cells can raise a row above the preferred height. Center against
  // the measured cell, including while a user resizes a row mid-edit.
  function center() {
    const cell = inline.parentElement;
    if (cell)
      inline.style.setProperty("--dattam-height", cell.offsetHeight + "px");
  }
  const size = win.ResizeObserver && new win.ResizeObserver(center);
  let replacing = false;
  function focus() {
    if (reveal) reveal();
    else grid.querySelector<HTMLElement>('td[tabindex="0"]')?.focus();
  }
  function sync() {
    const state = p.getSnapshot();
    if (state.mode !== "edit") {
      size?.disconnect();
      inline.remove();
      return;
    }
    syncDraft(inline, state.draft);
  }
  const off = p.subscribe(sync);
  function begin(seed?: string) {
    const state = p.getSnapshot();
    if (state.mode !== "navigate" || state.readOnly) return;
    const { row, column } = state.selection;
    // Collapse an extended selection so a projected view brings its anchor
    // back before mounting the draft. React windows may redraw asynchronously.
    if (state.extent.row !== row || state.extent.column !== column)
      p.select({ row, column });
    const cell = grid.querySelector<HTMLElement>(
      'td[data-row="' + row + '"][data-column="' + column + '"]',
    );
    const formula =
      seed === undefined
        ? state.formulaDraft
        : seed === "=" && state.canEditFormulas;
    if (cell || fallback)
      p.draft(seed ?? state.draft, formula ? "formula" : undefined);
    if (!cell) {
      if (fallback) {
        fallback.focus({ preventScroll: true });
      }
      return;
    }
    replacing = seed !== undefined;
    cell.append(inline);
    center();
    size?.observe(cell);
    revealEditor?.(cell);
    inline.focus();
    inline.setSelectionRange(inline.value.length, inline.value.length);
  }
  const lineBreak = bindDraft(inline, p);
  inline.onkeydown = (e) => {
    e.stopPropagation();
    if (e.isComposing) return;
    if (lineBreak(e)) return;
    if (e.key === "Escape") {
      e.preventDefault();
      p.cancel();
      focus();
      return;
    }
    const delta =
      e.key === "Enter"
        ? [1, 0]
        : e.key === "Tab"
          ? [0, e.shiftKey ? -1 : 1]
          : replacing && !e.shiftKey
            ? arrowDelta(e.key)
            : null;
    if (!delta) return;
    e.preventDefault();
    if (p.commit()) {
      p.move(delta[0], delta[1], false);
      focus();
    } else inline.focus();
  };
  for (const name of ["click", "dblclick", "paste", "pointerdown"] as const)
    inline.addEventListener(name, (e) => e.stopPropagation());
  function target(e: Event) {
    const t = e.target as HTMLElement;
    return t.tagName === "TD" && t.closest("table") === grid;
  }
  function accept(e: Event) {
    if (!target(e) || p.getSnapshot().mode !== "edit") return;
    if (!p.commit()) {
      e.preventDefault();
      e.stopImmediatePropagation();
      (inline.isConnected ? inline : fallback)?.focus({ preventScroll: true });
    }
  }
  // Wait for a click. A drag across cells must not commit an unfinished draft.
  grid.addEventListener("click", accept, capture);
  grid.addEventListener(
    "dblclick",
    (e) => {
      if (!target(e)) return;
      e.stopPropagation();
      e.preventDefault();
      begin();
    },
    capture,
  );
  grid.addEventListener(
    "keydown",
    (e) => {
      if (!target(e) || e.isComposing || p.getSnapshot().mode !== "navigate")
        return;
      const edit = e.key === "Enter" || e.key === "F2";
      if (
        !edit &&
        (e.key.length !== 1 ||
          (e.shiftKey && e.key === " ") ||
          e.ctrlKey ||
          e.metaKey ||
          e.altKey)
      )
        return;
      e.preventDefault();
      e.stopImmediatePropagation();
      begin(edit ? undefined : e.key);
    },
    capture,
  );
  return () => {
    off();
    events.abort();
    size?.disconnect();
    inline.remove();
    inline.onbeforeinput = inline.oninput = null;
    inline.onkeydown = null;
  };
}

// A native textarea reads CRLF as LF. Avoid replacing a matching native
// draft because it resets the caret and can discard local undo.
export function syncDraft(field: HTMLTextAreaElement, value: string) {
  const next = value.replace(/\r\n?/g, "\n");
  if (field.value !== next) field.value = next;
}

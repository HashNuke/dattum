import {
  highlightFormula,
  type FormulaHighlight,
  type WorkbookPresenter,
} from "@dattam/core";

type Field = HTMLTextAreaElement;

// Keep layout and native editing in the textarea. This sibling paints only
// text. It never becomes a focus target or participates in the clipboard.
function layer(field: Field, inline: boolean) {
  const doc = field.ownerDocument;
  const win = doc.defaultView!;
  const ink = doc.createElement("span");
  ink.hidden = true;
  ink.setAttribute("aria-hidden", "true");
  ink.className = "dattam-syntax";
  const old = ["spellcheck", "autocapitalize", "autocorrect"].map(
    (name) => [name, field.getAttribute(name)] as const,
  );
  field.spellcheck = false;
  field.setAttribute("autocapitalize", "off");
  field.setAttribute("autocorrect", "off");
  field.before(ink);
  const css = ink.style;
  function follow() {
    ink.scrollTop = field.scrollTop;
    ink.scrollLeft = field.scrollLeft;
  }
  function align() {
    const style = win.getComputedStyle(field);
    for (const key of [
      "font",
      "font-kerning",
      "font-variant",
      "line-height",
      "text-align",
      "text-transform",
      "text-indent",
      "direction",
      "tab-size",
      "letter-spacing",
      "word-spacing",
      "white-space",
      "overflow-wrap",
      "word-break",
      "padding",
      "border-width",
      "border-radius",
    ]) {
      css.setProperty(key, style.getPropertyValue(key));
    }
    if (inline) {
      const fill = win.getComputedStyle(field.parentElement!).backgroundColor;
      const rgb = fill.match(/[\d.]+/g)?.map(Number);
      if (rgb && rgb.length >= 3) {
        const [r, g, b] = rgb.map((v) => (v / 255) ** 2.2);
        const y = 0.2126 * r + 0.7152 * g + 0.0722 * b;
        ink.classList.toggle("dattam-ink-light", y < 0.18);
        // A middle-tone custom fill can make both palettes hard to read.
        css.backgroundColor = y >= 0.18 && y < 0.6 ? "white" : fill;
      }
    }
    follow();
  }
  const resize = new win.ResizeObserver(align);
  resize.observe(field);
  field.addEventListener("scroll", follow);
  function compose(e: CompositionEvent) {
    ink.classList.toggle("dattam-composing", e.type === "compositionstart");
    follow();
  }
  field.addEventListener("compositionstart", compose);
  field.addEventListener("compositionend", compose);
  let previous: string | undefined, previousSheet: string | undefined;
  return {
    field,
    paint(text: string, sheetName: string, parts: readonly FormulaHighlight[]) {
      // The same source on two sheets can resolve to different color groups.
      if (previous === text && previousSheet === sheetName) return align();
      previousSheet = sheetName;
      const content = doc.createDocumentFragment();
      for (const { start, end, kind, color } of parts) {
        const span = doc.createElement("span");
        span.textContent = text.slice(start, end);
        span.dataset.kind = kind;
        if (color !== undefined) span.dataset.color = String(color);
        content.append(span);
      }
      ink.replaceChildren(content);
      ink.toggleAttribute("data-newline", text.endsWith("\n"));
      previous = text;
      align();
    },
    remove() {
      resize.disconnect();
      field.removeEventListener("scroll", follow);
      field.removeEventListener("compositionstart", compose);
      field.removeEventListener("compositionend", compose);
      for (const [name, value] of old) {
        if (value === null) field.removeAttribute(name);
        else field.setAttribute(name, value);
      }
      ink.remove();
    },
  };
}

/**
 * Optional worksheet highlighting for a formula-enabled presenter. Pass as
 * the highlight option to mountWorksheet or WorksheetGrid and import
 * @dattam/dom/formula.css after the base stylesheet. The worksheet owns
 * cleanup. The input remains native during composition and forced colors.
 *
 * @example
 * const stop = mountWorksheet(host, { presenter, rows: 20, columns: 8, highlight: bindFormulaHighlights });
 * stop();
 */
export function bindFormulaHighlights(root: HTMLElement, p: WorkbookPresenter) {
  if (!p.getSnapshot().canEditFormulas) return () => {};
  const field = root.querySelector<Field>(".dattam-value-bar textarea")!;
  const wrap = root.ownerDocument.createElement("div");
  wrap.className = "dattam-formula-input";
  field.before(wrap);
  wrap.append(field);
  let bar: ReturnType<typeof layer> | undefined, cell: typeof bar;
  let queued = false,
    disposed = false;
  function paint() {
    queued = false;
    if (disposed) return;
    const state = p.getSnapshot();
    const sheet = state.book.sheets.find((s) => s.id === state.sheetId)!;
    // Native textareas expose LF even for authored CRLF source. Match
    // display offsets without rewriting the stored expression.
    const draft = state.draft.replace(/\r\n?/g, "\n");
    const parts = highlightFormula(
      { draft, formulaDraft: state.formulaDraft },
      sheet.name,
    );
    const inline = root.querySelector<Field>("textarea.dattam-editor");
    if (!parts.length || draft !== field.value) {
      bar?.remove();
      bar = undefined;
      cell?.remove();
      cell = undefined;
      return;
    }
    bar ??= layer(field, false);
    bar.paint(field.value, sheet.name, parts);
    if (inline && inline.value === draft) {
      if (cell && cell.field !== inline) {
        cell.remove();
        cell = undefined;
      }
      cell ??= layer(inline, true);
      cell.paint(inline.value, sheet.name, parts);
    }
  }
  function update() {
    // Remove the inline sibling synchronously before the renderer decides
    // whether a recycled cell can display its committed value. The draft
    // itself can be published just before the textarea is first attached.
    if (cell && p.getSnapshot().mode !== "edit") {
      cell.remove();
      cell = undefined;
    }
    if (!queued) {
      queued = true;
      queueMicrotask(paint);
    }
  }
  const off = p.subscribe(update);
  update();
  return () => {
    disposed = true;
    off();
    bar?.remove();
    cell?.remove();
    wrap.replaceWith(field);
  };
}

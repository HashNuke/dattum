import { copyTextMetrics } from "./formula-metrics.js";
import { ChevronDown } from "lucide";
import { artwork } from "./artwork.js";

/** A compact formula field owned by the caller. */
export type FormulaBarBinding = Readonly<{
  /** Refresh the line indicator after a programmatic value change. */
  refresh(): void;
  /** Remove the toggle and restore the original input attributes. */
  dispose(): void;
}>;

/**
 * Make an existing worksheet textarea one line tall with an accessible
 * expand button. The caller retains the field, its draft and its input events.
 * A native textarea keeps embedded newlines intact even in compact mode.
 * Import `@dattum/dom/formula.css` after the base styles.
 *
 * @example
 * const bar = bindFormulaBar(field);
 * field.value = "line one\nline two";
 * bar.refresh();
 * bar.dispose();
 */
export function bindFormulaBar(field: HTMLTextAreaElement): FormulaBarBinding {
  const doc = field.ownerDocument;
  const anchor = field.closest(".dattam-formula-input") ?? field;
  const button = doc.createElement("button");
  button.type = "button";
  button.className = "dattam-bar-toggle";
  const count = doc.createElement("span");
  button.append(count, artwork(doc, ChevronDown));
  anchor.after(button);
  const original = ["rows", "wrap", "data-dattam-expanded"].map(
    (key) => [key, field.getAttribute(key)] as const,
  );
  let expanded = false,
    disposed = false;
  let previous: string | undefined;
  function refresh() {
    const value = field.value;
    if (disposed || previous === value) return;
    previous = value;
    let lines = 1;
    for (let i = value.indexOf("\n"); i !== -1; i = value.indexOf("\n", i + 1))
      lines++;
    const hint = lines > 1 ? lines + " lines" : "";
    if (count.textContent !== hint) count.textContent = hint;
    title();
    if (hint) button.setAttribute("aria-description", hint);
    else button.removeAttribute("aria-description");
  }
  function title() {
    const action = button.getAttribute("aria-label")!;
    const hint = count.textContent;
    button.title = hint ? action + " · " + hint : action;
  }
  function show() {
    field.dataset.dattamExpanded = String(expanded);
    field.wrap = expanded ? "soft" : "off";
    field.rows = expanded ? 4 : 1;
    button.setAttribute("aria-expanded", String(expanded));
    button.setAttribute(
      "aria-label",
      (expanded ? "Collapse" : "Expand") + " formula bar",
    );
    title();
  }
  // Reflow can hide the caret even without a mode change, for example
  // when a phone rotates. Respect manual scrolling on an unfocused field.
  let width = 0,
    height = 0;
  function measure(toggle = false) {
    if (
      disposed ||
      (!toggle && width === field.clientWidth && height === field.clientHeight)
    )
      return;
    width = field.clientWidth;
    height = field.clientHeight;
    if (toggle || field.matches(":focus")) revealCaret(field);
  }
  const Observer = doc.defaultView?.ResizeObserver;
  const observer = Observer && new Observer(() => measure());
  observer?.observe(field);
  // Keep native selection and IME focus while the pointer toggles the field.
  button.onmousedown = (e) => e.preventDefault();
  button.onclick = () => {
    expanded = !expanded;
    show();
    measure(true);
  };
  field.addEventListener("input", refresh);
  show();
  refresh();
  return {
    refresh,
    dispose() {
      if (disposed) return;
      disposed = true;
      previous = undefined;
      observer?.disconnect();
      field.removeEventListener("input", refresh);
      button.onclick = button.onmousedown = null;
      button.remove();
      for (const [key, value] of original) {
        if (value === null) field.removeAttribute(key);
        else field.setAttribute(key, value);
      }
    },
  };
}

// Changing wrap can reset scroll offsets even when the selection is intact.
// Measure the active end once after reflow. Blurring and refocusing would
// also scroll it into view but can end composition and dismiss a keyboard.
function revealCaret(field: HTMLTextAreaElement) {
  const width = field.clientWidth,
    height = field.clientHeight;
  if (
    !width ||
    !height ||
    (field.scrollWidth <= width && field.scrollHeight <= height)
  )
    return;
  const doc = field.ownerDocument;
  const style = doc.defaultView!.getComputedStyle(field);
  const mirror = doc.createElement("div");
  mirror.setAttribute("aria-hidden", "true");
  const css = mirror.style;
  copyTextMetrics(style, css);
  css.position = "fixed";
  css.visibility = "hidden";
  css.inset = "0 auto auto 0";
  css.boxSizing = "border-box";
  css.width = width + "px";
  css.border = "0";
  // A terminating zero-width space gives a final empty line a text box.
  const text = doc.createTextNode(field.value + "\u200b");
  mirror.append(text);
  doc.body.append(mirror);
  try {
    const caret = doc.createRange();
    caret.setStart(
      text,
      field.selectionDirection === "backward"
        ? field.selectionStart
        : field.selectionEnd,
    );
    caret.collapse(true);
    const r = caret.getBoundingClientRect();
    const box = mirror.getBoundingClientRect();
    const x = r.x - box.x - field.scrollLeft;
    const y = r.y - box.y - field.scrollTop;
    const left = parseFloat(style.paddingLeft);
    const right = parseFloat(style.paddingRight);
    const top = parseFloat(style.paddingTop);
    const bottom = parseFloat(style.paddingBottom);
    if (x < left) field.scrollLeft += Math.floor(x - left);
    else if (x > width - right)
      field.scrollLeft += Math.ceil(x - width + right);
    if (y < top) field.scrollTop += Math.floor(y - top);
    else if (y + r.height > height - bottom)
      field.scrollTop += Math.ceil(y + r.height - height + bottom);
  } finally {
    mirror.remove();
  }
}

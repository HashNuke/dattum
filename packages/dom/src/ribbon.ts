import type { createWorksheetMenus } from "@dattam/core";
import {
  Baseline,
  Bold,
  ClipboardPaste,
  Copy,
  Grid2x2,
  Italic,
  PaintBucket,
  Redo2,
  Sigma,
  SquareFunction,
  RemoveFormatting,
  Table2,
  TextAlignCenter,
  TextAlignEnd,
  TextAlignStart,
  Underline,
  Undo2,
  WrapText,
  type IconNode,
} from "lucide";

// Named data keeps the catalog out of the bundle. This is the only layer
// that needs to know which artwork represents a spreadsheet command.
const icons: Record<string, IconNode> = {
  autoSum: Sigma,
  showFormulas: SquareFunction,
  paste: ClipboardPaste,
  copy: Copy,
  copyCsv: Table2,
  bold: Bold,
  italic: Italic,
  underline: Underline,
  border: Grid2x2,
  fill: PaintBucket,
  fontColor: Baseline,
  left: TextAlignStart,
  center: TextAlignCenter,
  right: TextAlignEnd,
  wrap: WrapText,
  undo: Undo2,
  redo: Redo2,
  clearStyle: RemoveFormatting,
};
// Create nodes in the embedding document, including iframe and popup hosts.
function artwork(doc: Document, icon: IconNode) {
  const ns = "http://www.w3.org/2000/svg";
  const svg = doc.createElementNS(ns, "svg");
  svg.setAttribute("class", "lucide");
  svg.setAttribute("viewBox", "0 0 24 24");
  svg.setAttribute("aria-hidden", "true");
  svg.setAttribute("focusable", "false");
  for (const [tag, attributes] of icon) {
    const el = doc.createElementNS(ns, tag);
    for (const [name, value] of Object.entries(attributes))
      el.setAttribute(name, String(value));
    svg.append(el);
  }
  return svg;
}
const captions: Record<string, string> = {
  autoSum: "AutoSum",
  showFormulas: "Show Formulas",
  currency: "$",
  percent: "%",
  groupDigits: ",",
  paste: "Paste",
  copy: "Copy",
  copyCsv: "Copy as CSV",
  wrap: "Wrap text",
  clearStyle: "Clear styles",
};
export function mountRibbon(
  host: HTMLElement,
  grid: HTMLTableElement,
  model: ReturnType<typeof createWorksheetMenus>,
  status: HTMLElement,
  signal: AbortSignal,
  focus: () => void,
  choose: (index: number, trigger: HTMLButtonElement, last: boolean) => void,
) {
  const doc = host.ownerDocument,
    root = doc.createElement("div");
  root.className = "dattam-ribbon";
  root.setAttribute("role", "toolbar");
  root.setAttribute("aria-label", "Home");
  if (!model.ribbon.length) return;
  let cursor = 0;
  const buttons: HTMLButtonElement[] = [];
  const groups = model.ribbon.map((group, i) => {
    const el = doc.createElement("div");
    el.className = "dattam-tools";
    el.setAttribute("role", "group");
    el.setAttribute("aria-label", group.label);
    const row = doc.createElement("div"),
      title = doc.createElement("span");
    title.textContent = group.label;
    el.append(row, title);
    root.append(el);
    return model.items("ribbon", i).map(({ id, label, choices }) => {
      if (id === null) {
        row.append(doc.createElement("hr"));
        return;
      }
      const b = doc.createElement("button");
      buttons.push(b);
      b.type = "button";
      b.dataset.command = id;
      b.title = label;
      b.setAttribute("aria-label", label);
      b.tabIndex = buttons.length === 1 ? 0 : -1;
      if (choices) {
        b.setAttribute("aria-haspopup", "menu");
        b.setAttribute("aria-expanded", "false");
        b.onkeydown = (e) => {
          if (e.key !== "ArrowUp" && e.key !== "ArrowDown") return;
          e.preventDefault();
          if (!signal.aborted) choose(i, b, e.key === "ArrowUp");
        };
      } else if (Object.hasOwn(icons, id)) {
        b.append(artwork(doc, icons[id]));
        if (Object.hasOwn(captions, id)) b.append(captions[id]);
      } else b.textContent = Object.hasOwn(captions, id) ? captions[id] : label;
      b.onmousedown = (e) => e.preventDefault();
      b.onclick = () => {
        if (signal.aborted) return;
        if (choices) choose(i, b, false);
        else invoke(b);
      };
      b.onfocus = () => {
        buttons[cursor].tabIndex = -1;
        cursor = buttons.indexOf(b);
        b.tabIndex = 0;
      };
      row.append(b);
      return b;
    });
  });
  function update() {
    if (signal.aborted) return;
    groups.forEach((list, i) =>
      model.items("ribbon", i).forEach((item, j) => {
        const b = list[j];
        if (!b) return;
        b.setAttribute("aria-disabled", String(item.disabled));
        if (item.choices) {
          b.dataset.current = item.current ?? "";
          const selected = item.choices.find((c) => c.key === item.current);
          const value =
            item.current === "mixed"
              ? "Mixed"
              : item.current === "custom"
                ? "Custom"
                : selected?.label;
          b.textContent = value ?? item.label;
          b.title = value ? item.label + " · " + value : item.label;
          b.setAttribute("aria-description", value ?? "Default");
          if (selected?.swatch)
            b.style.setProperty("--swatch", selected.swatch);
          else b.style.removeProperty("--swatch");
        }
        if (item.pressed !== undefined)
          b.setAttribute("aria-pressed", String(item.pressed));
        else b.removeAttribute("aria-pressed");
      }),
    );
  }
  function invoke(button: HTMLButtonElement) {
    if (button.getAttribute("aria-disabled") === "true" || signal.aborted)
      return;
    status.textContent = "";
    focus();
    const previous = doc.activeElement;
    void model
      .run(button.dataset.command!, "ribbon")
      .catch((error) => {
        if (!signal.aborted)
          status.textContent =
            error instanceof Error ? error.message : "Command failed";
      })
      .finally(() => {
        update();
        if (
          !signal.aborted &&
          previous &&
          grid.contains(previous) &&
          doc.activeElement === previous
        )
          focus();
      });
  }
  root.onkeydown = (e) => {
    if (e.key === "Escape") {
      e.preventDefault();
      focus();
      return;
    }
    if (e.key === "Home") cursor = 0;
    else if (e.key === "End") cursor = buttons.length - 1;
    else if (e.key === "ArrowLeft" || e.key === "ArrowRight")
      cursor =
        (cursor + (e.key === "ArrowLeft" ? -1 : 1) + buttons.length) %
        buttons.length;
    else return;
    e.preventDefault();
    buttons.forEach((b, j) => (b.tabIndex = j === cursor ? 0 : -1));
    buttons[cursor].focus();
  };
  grid.addEventListener(
    "keydown",
    (e) => {
      if (
        !(e.target as Element).matches("td") ||
        e.isComposing ||
        e.altKey ||
        e.shiftKey ||
        !(e.ctrlKey || e.metaKey)
      )
        return;
      const id = (
        { b: "bold", i: "italic", u: "underline" } as Record<string, string>
      )[e.key.toLowerCase()];
      const b = buttons.find((b) => b.dataset.command === id);
      if (b) {
        e.preventDefault();
        invoke(b);
      }
    },
    { signal },
  );
  host.insertBefore(root, status);
  update();
  return { update, root };
}

import { actionButton } from "./button.js";
import { arrowDelta } from "./keys.js";
import { artwork } from "./artwork.js";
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
  run: (id: string) => void,
  choose: (index: number, trigger: HTMLButtonElement, last: boolean) => void,
) {
  const doc = host.ownerDocument,
    root = doc.createElement("div");
  root.className = "dattam-ribbon";
  root.role = "toolbar";
  root.ariaLabel = "Home";
  if (!model.ribbon.length) return;
  let cursor = 0;
  const buttons: HTMLButtonElement[] = [];
  const groups = model.ribbon.map((group, i) => {
    const el = doc.createElement("div");
    el.className = "dattam-tools";
    el.role = "group";
    el.ariaLabel = group.label;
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
      const b = actionButton(doc);
      buttons.push(b);
      b.dataset.command = id;
      b.title = label;
      b.ariaLabel = label;
      b.tabIndex = buttons.length === 1 ? 0 : -1;
      if (choices) {
        b.ariaHasPopup = "menu";
        b.ariaExpanded = "false";
        b.onkeydown = (e) => {
          const dy = arrowDelta(e.key)?.[0];
          if (!dy) return;
          e.preventDefault();
          if (!signal.aborted) choose(i, b, dy < 0);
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
        b.ariaDisabled = String(item.disabled);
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
          b.ariaDescription = value ?? "Default";
          if (selected?.swatch)
            b.style.setProperty("--swatch", selected.swatch);
          else b.style.removeProperty("--swatch");
        }
        if (item.pressed !== undefined) b.ariaPressed = String(item.pressed);
        else b.removeAttribute("aria-pressed");
      }),
    );
  }
  function invoke(button: HTMLButtonElement) {
    if (button.ariaDisabled === "true" || signal.aborted) return;
    run(button.dataset.command!);
  }
  root.onkeydown = (e) => {
    if (e.key === "Escape") {
      e.preventDefault();
      focus();
      return;
    }
    const dx = arrowDelta(e.key)?.[1];
    if (e.key === "Home") cursor = 0;
    else if (e.key === "End") cursor = buttons.length - 1;
    else if (dx) cursor = (cursor + dx + buttons.length) % buttons.length;
    else return;
    e.preventDefault();
    buttons.forEach((b, j) => (b.tabIndex = j === cursor ? 0 : -1));
    buttons[cursor].focus();
    // Browsers can count a clipped sliver of the command as visible.
    // Reveal the whole button while keeping the nearby sheet in place.
    buttons[cursor].scrollIntoView?.({ block: "nearest", inline: "nearest" });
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

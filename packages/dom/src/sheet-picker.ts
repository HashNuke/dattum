import { Check, ChevronLeft, ChevronRight, Search, X } from "lucide";
import {
  worksheetTabs,
  type HiddenSheetSearch,
  type WorkbookPresenter,
} from "@dattum/core";
import { artwork } from "./artwork.js";

let serial = 0;

/** The native dialog owns keyboard focus. Keep the current sheet selected
 * while the search input points at the highlighted candidate. The owner
 * dismisses this particular instance when its captured view changes. */
export function sheetPicker(
  anchor: HTMLElement,
  snapshot: ReturnType<WorkbookPresenter["getSnapshot"]> | HiddenSheetSearch,
  finish: (id?: string) => void,
) {
  const doc = anchor.ownerDocument,
    win = doc.defaultView!;
  const dialog = doc.createElement("dialog"),
    head = doc.createElement("div"),
    input = doc.createElement("input"),
    list = doc.createElement("div"),
    empty = doc.createElement("div"),
    close = doc.createElement("button");
  const uid = "dattum-picker-" + ++serial;
  const restoring = typeof snapshot === "function";
  dialog.className = "dattum-picker";
  if (restoring) dialog.classList.add("dattum-hidden-picker");
  dialog.setAttribute("aria-label", restoring ? "Hidden sheets" : "All sheets");
  input.type = "search";
  input.autocomplete = "off";
  input.placeholder = restoring ? "Search hidden sheets" : "Search sheets";
  input.setAttribute("role", "combobox");
  input.setAttribute("aria-label", input.placeholder);
  input.setAttribute("aria-autocomplete", "list");
  input.setAttribute("aria-expanded", "true");
  input.setAttribute("aria-controls", uid);
  list.id = uid;
  list.setAttribute("role", "listbox");
  list.setAttribute(
    "aria-label",
    restoring ? "Hidden worksheets" : "Worksheets",
  );
  empty.setAttribute("role", "status");
  close.type = "button";
  close.setAttribute("aria-label", "Close sheet list");
  close.append(artwork(doc, X));
  close.onclick = () => finish();
  head.append(artwork(doc, Search), input, close);
  dialog.append(head, list, empty);

  let matches: readonly { id: string; label: string; selected?: boolean }[] =
      [],
    index = -1,
    offset = 0,
    more = false;
  const paging = restoring ? pages() : undefined;
  function pages() {
    const note = doc.createElement("p");
    note.id = uid + "-help";
    note.textContent = "Choose a sheet to show it.";
    input.setAttribute("aria-describedby", note.id);
    list.before(note);
    const bar = doc.createElement("footer"),
      previous = doc.createElement("button"),
      next = doc.createElement("button"),
      summary = doc.createElement("span");
    previous.type = next.type = "button";
    previous.setAttribute("aria-label", "Previous hidden sheets");
    next.setAttribute("aria-label", "Next hidden sheets");
    previous.append(artwork(doc, ChevronLeft));
    next.append(artwork(doc, ChevronRight));
    previous.onclick = () => page(false);
    next.onclick = () => page(true);
    summary.setAttribute("role", "status");
    bar.append(previous, summary, next);
    dialog.append(bar);
    return () => {
      previous.disabled = offset === 0;
      next.disabled = !more;
      bar.hidden = !offset && !more;
      summary.textContent = matches.length
        ? "Sheets " + (offset + 1) + "–" + (offset + matches.length)
        : "";
    };
  }
  function page(forward: boolean) {
    if (forward ? !more : !offset) return;
    offset = forward ? offset + matches.length : Math.max(0, offset - 50);
    filter();
    input.focus({ preventScroll: true });
  }
  function highlight(next: number) {
    const previous = list.children[index];
    previous?.removeAttribute("data-highlighted");
    index = next;
    const row = list.children[index] as HTMLElement | undefined;
    if (!row) {
      input.removeAttribute("aria-activedescendant");
      return;
    }
    input.setAttribute("aria-activedescendant", row.id);
    row.setAttribute("data-highlighted", "");
    const { top, bottom } = row.getBoundingClientRect();
    const bounds = list.getBoundingClientRect();
    if (top < bounds.top) list.scrollTop += top - bounds.top;
    else if (bottom > bounds.bottom) list.scrollTop += bottom - bounds.bottom;
  }
  // Native close removes the open flag synchronously and delivers the
  // close event later. Ignore a retained row or key event in between.
  function choose(id: string) {
    finish(dialog.open && dialog.isConnected ? id : undefined);
  }
  function filter() {
    if (typeof snapshot === "function") {
      const result = snapshot(input.value, offset);
      matches = result.matches;
      more = result.more;
      paging!();
    } else matches = worksheetTabs(snapshot, input.value);
    empty.hidden = matches.length !== 0;
    empty.textContent = matches.length ? "" : "No matching sheets";
    list.replaceChildren(
      ...matches.map(({ label, id, selected }, i) => {
        const row = doc.createElement("div");
        row.id = uid + "-" + i;
        row.setAttribute("role", "option");
        row.setAttribute("aria-selected", String(!!selected));
        row.textContent = label;
        if (selected) row.prepend(artwork(doc, Check));
        row.onmousedown = (e) => e.preventDefault();
        row.onclick = () => {
          if (row.parentNode === list) choose(id);
        };
        return row;
      }),
    );
    const current = matches.findIndex((item) => item.selected);
    highlight(matches.length ? Math.max(0, current) : -1);
  }
  input.oninput = () => {
    offset = 0;
    filter();
  };
  input.onkeydown = (e) => {
    if (e.isComposing || e.ctrlKey || e.metaKey || e.altKey || e.shiftKey)
      return;
    if (restoring && (e.key === "PageUp" || e.key === "PageDown")) {
      e.preventDefault();
      page(e.key === "PageDown");
      return;
    }
    const n = matches.length;
    if (e.key === "Enter") {
      e.preventDefault();
      if (index >= 0) choose(matches[index].id);
      return;
    }
    if (!n) return;
    // Leave the native editing keys alone when the user has typed a query.
    if (e.key === "ArrowDown") highlight((index + 1) % n);
    else if (e.key === "ArrowUp") highlight((index + n - 1) % n);
    else if (e.key === "Home" && !input.value) highlight(0);
    else if (e.key === "End" && !input.value) highlight(n - 1);
    else return;
    e.preventDefault();
  };
  dialog.onkeydown = (e) => {
    if (!e.isComposing && e.key === "Escape") {
      e.preventDefault();
      finish();
    }
    e.stopPropagation();
  };
  dialog.oncancel = (e) => {
    e.preventDefault();
    finish();
  };
  dialog.onclose = () => finish();
  dialog.onclick = (e) => {
    if (e.target !== dialog) return;
    const { top, bottom, left, right } = dialog.getBoundingClientRect();
    if (
      e.clientY < top ||
      e.clientY > bottom ||
      e.clientX < left ||
      e.clientX > right
    )
      finish();
  };
  function position() {
    if (restoring) {
      // Centering is handled by CSS. A rotation can still clip the row
      // targeted by Enter, so restore it inside the resized list.
      if (index >= 0) highlight(index);
      return;
    }
    const { left, top } = anchor.getBoundingClientRect();
    // The All sheets list needs space for a wrapping tab in addition to
    // the optional actions and last-visible explanation on touch screens.
    const extra = dialog.querySelector("footer")?.offsetHeight ?? 0;
    const bottom = Math.max(
      8,
      Math.min(win.innerHeight - top + 4, win.innerHeight - 180 - extra),
    );
    dialog.style.bottom = bottom + "px";
    dialog.style.maxHeight = Math.max(0, win.innerHeight - bottom - 8) + "px";
    dialog.style.left =
      Math.max(8, Math.min(left - 4, win.innerWidth - dialog.offsetWidth - 8)) +
      "px";
    if (index >= 0) highlight(index);
  }
  return {
    show() {
      dialog.showModal();
      // The initial focus can synchronously tear down the whole view.
      if (!dialog.open) return;
      position();
      filter();
      if (!dialog.open) return;
      win.addEventListener("resize", position);
      input.focus({ preventScroll: true });
    },
    dialog,
    dispose() {
      win.removeEventListener("resize", position);
      dialog.onclose = null;
      if (dialog.open) dialog.close();
      dialog.remove();
    },
  };
}

/** Ask which normally hidden worksheet to restore. Use the search function
 * supplied to `sheetVisibilityCommands`. The user can search, page, or cancel
 * with Escape. Import `@dattum/dom/sheets.css` for the responsive dialog.
 * Abort when its view changes or unmounts. Cancellation resolves to undefined.
 * Only the owning command may apply the choice to the workbook.
 *
 * @example
 * ```ts
 * const lifetime = new AbortController();
 * const commands = sheetVisibilityCommands(visibility,presenter,
 *   search=>chooseHiddenSheet(host,search,lifetime.signal));
 * // On unmount, close any active picker.
 * lifetime.abort();
 * ```
 */
export function chooseHiddenSheet(
  host: HTMLElement,
  search: HiddenSheetSearch,
  signal?: AbortSignal,
): Promise<string | undefined> {
  return new Promise((resolve, reject) => {
    if (signal?.aborted || !host.isConnected) {
      resolve(undefined);
      return;
    }
    let open = true;
    const picker = sheetPicker(host, search, finish);
    const abort = () => finish();
    function finish(id?: string) {
      if (!open) return;
      open = false;
      signal?.removeEventListener("abort", abort);
      picker.dispose();
      resolve(signal?.aborted ? undefined : id);
    }
    signal?.addEventListener("abort", abort, { once: true });
    try {
      host.append(picker.dialog);
      picker.show();
    } catch (error) {
      reject(error);
      finish();
    }
  });
}

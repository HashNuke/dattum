import { createNameBox, type WorkbookPresenter } from "@dattum/core";
import { focusTarget } from "./grid-focus.js";

type Snapshot = ReturnType<WorkbookPresenter["getSnapshot"]>;

/** Hooks for a worksheet whose viewport is owned by the host. */
export type NameBoxOptions = Readonly<{
  /** Defer automatic document switches during address entry. Return a
   * cleanup function to release the hold on blur or disposal. */
  hold?: () => () => void;
  /** Save the outgoing viewport before crossing to a different sheet. */
  beforeSwitch?: (outgoing: string) => void;
  /** Reveal and focus the moving endpoint after the host renders it.
   * By default the binding focuses the current cell of mountWorksheet. */
  onNavigate?: (landing: Snapshot) => void;
  /** Return focus on Escape without requesting a new scroll position. */
  onCancel?: () => void;
}>;

let nextId = 0;

/**
 * Replace a live worksheet address label with an editable name box.
 * Pass the label element whose text the host keeps current. Include
 * `@dattum/dom/name-box.css` after the base styles. The presenter and
 * the label remain owned by the host. Dispose before unmounting either.
 * @example
 * const label = host.querySelector<HTMLElement>(".dattum-value-bar strong")!;
 * const binding = bindNameBox(label, presenter);
 * binding.dispose();
 */
export function bindNameBox(
  label: HTMLElement,
  presenter: WorkbookPresenter,
  options: NameBoxOptions = {},
): {
  /** Stop observing the field, remove its alert and restore the address label. */
  dispose(): void;
} {
  const doc = label.ownerDocument;
  const win = doc.defaultView!;
  const controller = new win.AbortController();
  const { signal } = controller;
  const box = createNameBox(presenter);
  const input = doc.createElement("input");
  const error = doc.createElement("span");
  const display = label.style.display;
  label.style.display = "none";
  input.type = "text";
  input.className = "dattum-name-box";
  input.autocomplete = "off";
  input.spellcheck = false;
  input.setAttribute("aria-label", "Name box");
  input.setAttribute(
    "aria-description",
    "Enter a cell or range like B2:E5. Press Escape to cancel.",
  );
  input.enterKeyHint = "go";
  error.className = "dattum-address-error";
  error.setAttribute("role", "alert");
  do error.id = "dattum-address-error-" + ++nextId;
  while (doc.getElementById(error.id));
  error.hidden = true;
  label.after(input, error);

  function place() {
    if (error.hidden) return;
    const rect = input.getBoundingClientRect();
    const above =
      rect.bottom + error.offsetHeight + 6 > win.innerHeight &&
      rect.top > error.offsetHeight + 6;
    error.style.top =
      (above ? rect.top - error.offsetHeight - 3 : rect.bottom + 3) + "px";
    error.style.left =
      Math.max(4, Math.min(rect.left, win.innerWidth - error.offsetWidth - 4)) +
      "px";
  }
  function refresh() {
    if (signal.aborted) return;
    const state = box.read();
    if (input.value !== state.text) input.value = state.text;
    input.title = state.text;
    input.disabled = state.disabled;
    if (state.error) {
      input.setAttribute("aria-invalid", "true");
      input.setAttribute("aria-describedby", error.id);
      error.hidden = false;
      if (error.textContent !== state.error) error.textContent = state.error;
      place();
    } else {
      input.removeAttribute("aria-invalid");
      input.removeAttribute("aria-describedby");
      error.hidden = true;
      error.textContent = "";
    }
  }
  function restore(preserve: boolean) {
    const target = label
      .closest(".dattum-sheet")
      ?.querySelector<HTMLElement>('td[tabindex="0"]');
    focusTarget(presenter, target ?? null, preserve);
  }
  let composing = false,
    selectOnClick = false;
  input.addEventListener(
    "pointerdown",
    () => {
      selectOnClick = !input.matches(":focus");
    },
    { signal },
  );
  let release: (() => void) | undefined;
  function releaseHold() {
    const end = release;
    release = undefined;
    end?.();
  }
  input.addEventListener(
    "focus",
    () => {
      input.select();
      const end = options.hold?.();
      // A host can unmount or move focus while registering the hold.
      if (signal.aborted || !input.matches(":focus") || release) end?.();
      else release = end;
    },
    { signal },
  );
  input.addEventListener(
    "click",
    () => {
      if (selectOnClick && input.selectionStart === input.selectionEnd)
        input.select();
      selectOnClick = false;
    },
    { signal },
  );
  input.addEventListener(
    "input",
    () => {
      box.input(input.value);
      refresh();
    },
    { signal },
  );
  input.addEventListener(
    "blur",
    () => {
      composing = selectOnClick = false;
      box.cancel();
      refresh();
      releaseHold();
    },
    { signal },
  );
  input.addEventListener(
    "compositionstart",
    () => {
      composing = true;
    },
    { signal },
  );
  input.addEventListener(
    "compositionend",
    () => {
      composing = false;
    },
    { signal },
  );
  for (const key of ["copy", "cut", "paste"])
    input.addEventListener(key, (e) => e.stopPropagation(), { signal });
  input.addEventListener(
    "keydown",
    (event) => {
      event.stopPropagation();
      if (composing || event.isComposing || event.keyCode === 229) return;
      if (event.key !== "Enter" && event.key !== "Escape") return;
      event.preventDefault();
      if (input.disabled || presenter.isDisposed()) return;
      if (event.key === "Escape") {
        box.cancel();
        refresh();
        if (options.onCancel) options.onCancel();
        else restore(true);
        return;
      }
      const landing = box.submit(options.beforeSwitch);
      refresh();
      // A view change can dispose this field or deliberately focus a new
      // surface before the initiating submit returns.
      if (
        !landing ||
        signal.aborted ||
        !input.matches(":focus") ||
        presenter.isDisposed() ||
        landing !== presenter.getSnapshot()
      )
        return;
      if (options.onNavigate) options.onNavigate(landing);
      else restore(false);
    },
    { signal },
  );
  win.addEventListener("resize", place, { signal });
  doc.addEventListener("scroll", place, { capture: true, signal });
  const stop = presenter.subscribe(refresh);
  refresh();
  return {
    dispose() {
      if (signal.aborted) return;
      controller.abort();
      stop();
      box.dispose();
      input.remove();
      error.remove();
      label.style.display = display;
      releaseHold();
    },
  };
}

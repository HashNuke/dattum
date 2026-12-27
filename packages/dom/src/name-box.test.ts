// @vitest-environment jsdom
import { expect, it, vi } from "vitest";
import {
  createWorkbook,
  createWorkbookEditor,
  createWorkbookPresenter,
  parseAddress,
  selectionAddress,
} from "@dattum/core";
import { bindNameBox, mountWorksheet, type NameBoxOptions } from "./index.js";

function fixture(options?: NameBoxOptions) {
  const editor = createWorkbookEditor(
    createWorkbook([
      { id: "a", name: "Sales" },
      { id: "b", name: "Q1 Sales" },
    ]),
  );
  const p = createWorkbookPresenter(editor);
  const host = document.createElement("div");
  document.body.append(host);
  const unmount = mountWorksheet(host, { rows: 4, columns: 4, presenter: p });
  const label = host.querySelector<HTMLElement>(".dattum-value-bar strong")!;
  const binding = bindNameBox(label, p, options);
  const input = host.querySelector<HTMLInputElement>(
    'input[aria-label="Name box"]',
  )!;
  function type(text: string) {
    input.focus();
    input.value = text;
    input.dispatchEvent(new Event("input", { bubbles: true }));
  }
  function key(key: string, isComposing = false) {
    const event = new KeyboardEvent("keydown", {
      key,
      isComposing,
      bubbles: true,
      cancelable: true,
    });
    input.dispatchEvent(event);
    return event.defaultPrevented;
  }
  function done() {
    binding.dispose();
    unmount();
    p.dispose();
    host.remove();
  }
  return { editor, p, label, input, host, key, type, binding, done };
}

it("labels the address control, selects on focus and lands on the range extent", () => {
  const { p, label, input, host, type, key, done } = fixture();
  expect(label.style.display).toBe("none");
  expect(input.value).toBe("A1");
  input.focus();
  expect([input.selectionStart, input.selectionEnd]).toEqual([0, 2]);
  type("'Q1 Sales'!$B$2:Z1000");
  expect(key("Enter")).toBe(true);
  expect(input.value).toBe("B2:Z1000");
  expect(p.getSnapshot().sheetId).toBe("b");
  expect(document.activeElement).toBe(host.querySelector('td[tabindex="0"]'));
  expect(p.getSnapshot().extent).toEqual(parseAddress("Z1000"));
  type("A1");
  expect(key("Escape")).toBe(true);
  expect(input.value).toBe("B2:Z1000");
  expect(document.activeElement).toBe(host.querySelector('td[tabindex="0"]'));
  done();
});

it("associates a correctable error and cancels it on blur without taking focus back", () => {
  const { p, input, host, type, key, done } = fixture();
  const previous = p.getSnapshot();
  type("B0");
  key("Enter");
  expect(document.activeElement).toBe(input);
  expect(input.value).toBe("B0");
  expect(input.getAttribute("aria-invalid")).toBe("true");
  const alert = document.getElementById(
    input.getAttribute("aria-describedby")!,
  )!;
  expect(alert.getAttribute("role")).toBe("alert");
  expect(alert.textContent).toContain("XFD1048576");
  expect(alert.hidden).toBe(false);
  expect(p.getSnapshot()).toBe(previous);
  type("D5");
  expect(alert.hidden).toBe(true);
  expect(input.hasAttribute("aria-invalid")).toBe(false);
  type("B0");
  key("Enter");
  expect(key("Tab")).toBe(false);
  const other = host.querySelector("textarea")!;
  other.focus();
  expect(document.activeElement).toBe(other);
  expect(input.value).toBe("A1");
  expect(alert.hidden).toBe(true);
  expect(input.hasAttribute("aria-describedby")).toBe(false);
  done();
});

it("isolates native clipboard and IME behavior and keeps the caret over passive edits", () => {
  const { p, editor, host, input, type, key, done } = fixture();
  const listener = vi.fn();
  for (const kind of ["keydown", "paste", "copy", "cut"])
    host.addEventListener(kind, listener);
  type("D7");
  input.setSelectionRange(1, 1);
  editor.apply(0, [{ sheetId: "b", row: 0, column: 0, value: 1 }]);
  expect(input.selectionStart).toBe(1);
  key("Enter", true);
  input.dispatchEvent(new Event("compositionstart"));
  key("Enter");
  expect(selectionAddress(p.getSnapshot())).toBe("A1");
  input.dispatchEvent(new Event("compositionend"));
  for (const kind of ["paste", "copy", "cut"]) {
    expect(
      input.dispatchEvent(new Event(kind, { bubbles: true, cancelable: true })),
    ).toBe(true);
  }
  expect(listener).not.toHaveBeenCalled();
  key("Enter");
  expect(input.value).toBe("D7");
  done();
});

it("disables during drafts and paste review, clears a lost target and restores the label on repeated disposal", () => {
  const { p, label, host, input, binding, type, key, done } = fixture();
  type("Z1");
  p.selectColumn(1);
  expect(input.value).toBe("B:B");
  p.cancel();
  p.draft("pending");
  expect(input.disabled).toBe(true);
  p.cancel();
  expect(p.previewPaste("X\tY")).toBe(true);
  expect(input.disabled).toBe(true);
  p.cancel();
  type("XFE1");
  key("Enter");
  const id = input.getAttribute("aria-describedby")!;
  binding.dispose();
  binding.dispose();
  expect(input.isConnected).toBe(false);
  expect(document.getElementById(id)).toBeNull();
  expect(label.style.display).toBe("");
  expect(host.querySelector("strong")).toBe(label);
  p.select(parseAddress("C2"));
  key("Enter");
  expect(label.textContent).toBe("C2");
  done();
});

it("saves the old viewport and delegates to a virtual host only for a current landing", () => {
  const onNavigate = vi.fn(),
    beforeSwitch = vi.fn();
  const { p, type, key, input, done } = fixture({ beforeSwitch, onNavigate });
  type("'Q1 Sales'!B5");
  key("Enter");
  expect(beforeSwitch).toHaveBeenCalledExactlyOnceWith("a");
  expect(onNavigate).toHaveBeenCalledExactlyOnceWith(p.getSnapshot());
  input.blur();
  const stop = p.subscribe(() => {
    stop();
    p.select(parseAddress("A4"));
  });
  type("D2");
  key("Enter");
  expect(input.value).toBe("A4");
  expect(onNavigate).toHaveBeenCalledTimes(1);
  done();
});

it("hands focus to the grid when embedded in a shadow root", () => {
  const { p, host, type, key, done } = fixture();
  const wrapper = document.body.appendChild(document.createElement("section"));
  const shadow = wrapper.attachShadow({ mode: "open" });
  shadow.append(host);
  type("D4");
  key("Enter");
  expect(p.getSnapshot().selection).toEqual(parseAddress("D4"));
  expect(shadow.activeElement?.tagName).toBe("TD");
  done();
  wrapper.remove();
});

it("releases a host activation hold on blur and on unmount, exactly once per visit", () => {
  const release = vi.fn(),
    hold = vi.fn(() => release);
  const { type, key, binding, input, done } = fixture({ hold });
  type("XFE1");
  key("Enter");
  expect(hold).toHaveBeenCalledOnce();
  expect(release).not.toHaveBeenCalled();
  input.blur();
  expect(release).toHaveBeenCalledOnce();
  type("B8");
  expect(hold).toHaveBeenCalledTimes(2);
  binding.dispose();
  binding.dispose();
  expect(release).toHaveBeenCalledTimes(2);
  done();
});

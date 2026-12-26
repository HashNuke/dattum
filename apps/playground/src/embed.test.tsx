// @vitest-environment jsdom
import { it, expect } from "vitest";
import { StrictMode, Suspense } from "react";
import { flushSync } from "react-dom";
import { createRoot } from "react-dom/client";
import { WorkbookSheet } from "@dattam/react";
import {
  createWorkbook,
  createSpreadsheet,
  type WorkbookEditor,
} from "@dattam/core";
function sample(value: string) {
  const editor = createSpreadsheet({
    workbook: createWorkbook([
      { name: "Sheet", id: "s", cells: [{ row: 0, column: 0, value }] },
    ]),
  });
  let active = 0;
  const host: WorkbookEditor = {
    ...editor,
    subscribe(fn) {
      const off = editor.subscribe(fn);
      active++;
      return () => {
        active--;
        off();
      };
    },
  };
  return { host, count: () => active };
}
it("mounts the prebuilt Home ribbon and releases the previous editor on replacement and unmount", () => {
  const a = sample("Tea"),
    b = sample("Coffee");
  const host = document.createElement("div"),
    root = createRoot(host);
  const render = (editor: WorkbookEditor) =>
    flushSync(() =>
      root.render(
        <StrictMode>
          <WorkbookSheet editor={editor} rows={4} columns={4} />
        </StrictMode>,
      ),
    );
  render(a.host);
  expect(host.querySelector("td")?.textContent).toBe("Tea");
  expect(host.querySelectorAll('[role="toolbar"]')).toHaveLength(1);
  expect(a.count()).toBe(1);
  render(b.host);
  expect(a.count()).toBe(0);
  expect(host.querySelector("td")?.textContent).toBe("Coffee");
  expect(b.count()).toBe(1);
  root.unmount();
  expect(b.count()).toBe(0);
});
it("remounts the prebuilt sheet after a Suspense boundary hides it", () => {
  const a = sample("Tea"),
    host = document.createElement("div"),
    root = createRoot(host);
  const pending = new Promise(() => {});
  function Pause({ hide }: { hide: boolean }) {
    if (hide) throw pending;
    return null;
  }
  const render = (hide: boolean) =>
    flushSync(() =>
      root.render(
        <Suspense fallback="Waiting">
          <WorkbookSheet editor={a.host} />
          <Pause hide={hide} />
        </Suspense>,
      ),
    );
  render(false);
  render(true);
  render(false);
  expect(host.querySelector("td")?.textContent).toBe("Tea");
  expect(a.count()).toBe(1);
  root.unmount();
  expect(a.count()).toBe(0);
});

import { mountGrid } from "@dattum/dom";
import { Grid, DattamProvider } from "@dattum/react";
import { flushSync } from "react-dom";
import { createRoot } from "react-dom/client";
import type { Mount } from "./replay";

function press(target: HTMLElement, key: string) {
  target.dispatchEvent(
    new KeyboardEvent("keydown", { key, bubbles: true, cancelable: true }),
  );
}

/** Drive rendered elements through events. React uses its own production root, without StrictMode. */
export function mountPath(
  host: HTMLElement,
  frame: () => Promise<void>,
): Mount {
  return (path, view) => {
    const area = document.createElement("div");
    area.className = "dattam-viewport";
    const sort = document.createElement("button");
    sort.textContent = "Sort by label";
    sort.onclick = () => view.send({ type: "sort", field: "label" });
    host.replaceChildren(sort, area);
    const root = path === "react" ? createRoot(area) : null;
    let remove: () => void;
    try {
      if (root) {
        flushSync(() =>
          root.render(
            <DattamProvider editor={view.editor}>
              <Grid presenter={view} />
            </DattamProvider>,
          ),
        );
        remove = () => root.unmount();
      } else remove = mountGrid(area, view.editor, view);
    } catch (error) {
      root?.unmount();
      host.replaceChildren();
      throw error;
    }
    let target: HTMLElement | undefined;
    const cell = (row: number) =>
      area.querySelector("tbody")!.rows[row].cells[4];
    return {
      frame,
      observe(callback) {
        const observer = new MutationObserver(callback);
        observer.observe(area, {
          childList: true,
          subtree: true,
          attributes: true,
          characterData: true,
        });
        return () => observer.disconnect();
      },
      act(step) {
        const td = cell(100);
        switch (step) {
          case "select":
            td.click();
            break;
          case "begin":
          case "restart":
            press(td, "Enter");
            break;
          case "type":
          case "replace": {
            const input = td.querySelector("textarea")!;
            input.value = step === "type" ? "502" : "999";
            input.dispatchEvent(new Event("input", { bubbles: true }));
            break;
          }
          case "commit":
          case "cancel":
            press(
              td.querySelector("textarea")!,
              step === "commit" ? "Enter" : "Escape",
            );
            break;
          case "sort":
            sort.click();
            break;
        }
      },
      verify(row, expected) {
        const cells = area.querySelectorAll("td");
        const count = cells.length;
        for (let i = 0; i < count; i++) {
          const r = Math.floor(i / 8),
            c = i % 8;
          if (
            cells[i].textContent !==
            (r === row && c === 3 ? "502" : expected[r]?.[c])
          )
            throw Error("Incorrect rendered cell " + i);
        }
        target = cell(row);
        const selected = cell(row);
        if (
          count !== 1600 ||
          document.activeElement !== selected ||
          area.querySelectorAll('[aria-selected="true"]').length !== 1 ||
          selected.getAttribute("aria-selected") !== "true" ||
          selected.textContent !== "502" ||
          area.querySelector("textarea")
        )
          throw Error("Incorrect rendered state or focus");
        return count;
      },
      checkDetached() {
        if (target?.isConnected || target?.textContent !== "502")
          throw Error("Detached cell changed after probe");
      },
      dispose() {
        remove();
        host.replaceChildren();
      },
    };
  };
}

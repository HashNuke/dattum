// @vitest-environment jsdom
import { it, expect, vi } from "vitest";
import { createRoot } from "react-dom/client";
import { flushSync } from "react-dom";
import { createSpreadsheet } from "@dattum/core";
import { mountGrid } from "@dattum/dom";
import { DattumProvider, Grid } from "@dattum/react";
import { useExample } from "./src/Contents";

it("shares the Dattum grid styling between a plain host and the React provider", () => {
  const editor = createSpreadsheet({ initialData: [["Tea"]] });
  const plain = document.createElement("section");
  const host = document.createElement("section");
  const root = createRoot(host);
  const dispose = mountGrid(plain, editor);
  try {
    expect(plain.querySelector("table.dattum td")?.textContent).toBe("Tea");
    flushSync(() =>
      root.render(
        <DattumProvider editor={editor}>
          <Grid />
        </DattumProvider>,
      ),
    );
    expect(host.querySelector("table.dattum td")?.textContent).toBe("Tea");
  } finally {
    root.unmount();
    dispose();
  }
});

it("identifies the Dattum playground when navigating to and from a demo", () => {
  const prev = document.title;
  const scroll = vi.spyOn(window, "scrollTo").mockImplementation(() => {});
  const root = createRoot(document.createElement("section"));
  function Demo() {
    useExample();
    return null;
  }
  try {
    flushSync(() => root.render(<Demo />));
    expect(document.title).toBe("Playgrounds · Dattum");
    history.pushState({}, "", "/demos/presence/");
    flushSync(() => window.dispatchEvent(new PopStateEvent("popstate")));
    expect(document.title).toBe("Presence · Dattum");
  } finally {
    root.unmount();
    history.replaceState({}, "", "/");
    scroll.mockRestore();
    document.title = prev;
  }
});

// @vitest-environment jsdom
import { it, expect } from "vitest";
import { flushSync } from "react-dom";
import { createRoot } from "react-dom/client";
import { createDataGrid } from "@dattum/core";
import { Presentation } from "./Presentation";

it("shows a committed value beside an independent draft and toggles the DOM peer", () => {
  const editor = createDataGrid({
    columns: [{ field: "item", title: "Item" }],
    rows: [
      { id: "1", item: "Tea" },
      { id: "2", item: "Coffee" },
    ],
  });
  const host = document.createElement("div");
  document.body.append(host);
  const root = createRoot(host);
  try {
    flushSync(() => root.render(<Presentation editor={editor} />));
    const grids = () => host.querySelectorAll("table");
    const click = (label: string) =>
      flushSync(() =>
        Array.from(host.querySelectorAll("button"))
          .find((b) => b.textContent === label)!
          .click(),
      );
    expect(grids()).toHaveLength(2);
    flushSync(() =>
      grids()[0]
        .querySelector("td")!
        .dispatchEvent(
          new KeyboardEvent("keydown", { key: "M", bubbles: true }),
        ),
    );
    expect(host.querySelector("aside")!.textContent).toContain("DraftM");
    expect(host.querySelector("aside")!.textContent).toContain("Tea");
    click("Sort item A–Z");
    expect(host.querySelector("aside")!.textContent).toContain("Sortitem A–Z");
    expect(
      grids()[0].querySelectorAll("td")[1].querySelector("textarea")!.value,
    ).toBe("M");
    click("Commit");
    expect(grids()[1].querySelectorAll("td")[1].textContent).toBe("M");
    click("Hide DOM view");
    expect(grids()).toHaveLength(1);
    click("Hide inspector");
    expect(host.querySelector("aside")).toBeNull();
  } finally {
    root.unmount();
    host.remove();
  }
});

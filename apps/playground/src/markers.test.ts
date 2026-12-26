// @vitest-environment jsdom
import { expect, it } from "vitest";
import { createWorkspace } from "./workspace";
import { bindDirtyMarkers } from "./markers";

it("describes changed positions on reused rows and cleans up without deleting host descriptions", async () => {
  const desk = createWorkspace();
  const { changes, presenter } = desk.getSnapshot().active;
  const host = document.createElement("section");
  host.innerHTML =
    '<table class="dattam" data-sheet-id="sales"><tbody><tr><td data-row="1" data-column="2"></td></tr></tbody></table>';
  const td = host.querySelector("td")!;
  const stop = bindDirtyMarkers(host, changes);
  presenter.draft("4");
  presenter.commit();
  expect(td.getAttribute("aria-description")).toBe("Changed since baseline");
  expect(td.hasAttribute("data-dirty")).toBe(true);
  td.dataset.row = "2";
  await Promise.resolve();
  expect(td.hasAttribute("aria-description")).toBe(false);
  expect(td.hasAttribute("data-dirty")).toBe(false);
  td.setAttribute("aria-description", "Required");
  td.dataset.row = "1";
  await Promise.resolve();
  expect(td.getAttribute("aria-description")).toBe(
    "Required. Changed since baseline",
  );
  host.querySelector("table")!.dataset.sheetId = "inventory";
  await Promise.resolve();
  expect(td.getAttribute("aria-description")).toBe("Required");
  host.querySelector("table")!.dataset.sheetId = "sales";
  await Promise.resolve();
  expect(td.hasAttribute("data-dirty")).toBe(true);
  stop();
  expect(td.getAttribute("aria-description")).toBe("Required");
  expect(td.hasAttribute("data-dirty")).toBe(false);
  presenter.undo();
  presenter.redo();
  expect(td.hasAttribute("data-dirty")).toBe(false);
  desk.dispose();
});

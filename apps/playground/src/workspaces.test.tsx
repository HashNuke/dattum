// @vitest-environment jsdom
import { test, expect } from "vitest";
import { createRoot } from "react-dom/client";
import { flushSync } from "react-dom";
import { mountGrid } from "@dattum/dom";
import {
  DataGrid,
  Spreadsheet,
  Grid,
  DattamProvider,
  useEditorState,
} from "@dattum/react";
import {
  createSpreadsheet,
  createDataGrid,
  address,
  readCell,
  SORT_COMMAND,
} from "@dattum/core";

const config = {
  columns: [{ title: "Item", field: "item" }],
  rows: [
    { id: "1", item: "Tea" },
    { id: "2", item: "Coffee" },
  ],
};
function key(target: Element, key: string) {
  target.dispatchEvent(
    new KeyboardEvent("keydown", { key, bubbles: true, cancelable: true }),
  );
}
test("plain DOM editing follows the selected record after a sort", () => {
  const host = document.createElement("div");
  const editor = createDataGrid(config);
  const unmount = mountGrid(host, editor);
  editor.dispatchCommand(SORT_COMMAND, { field: "item", descending: false });
  const selected = host.querySelector("[aria-selected]")!;
  expect(selected.textContent).toBe("Tea");
  key(selected, "Enter");
  const input = host.querySelector("textarea")!;
  input.value = "Green tea";
  key(input, "Enter");
  expect(editor.getState().data).toMatchObject({
    rows: [config.rows[1], { id: "1", item: "Green tea" }],
  });
  unmount();
  expect(host.childElementCount).toBe(0);
});
test("React selection and committed data share one editor with the DOM grid", () => {
  const host = document.createElement("div");
  const root = createRoot(host);
  const editor = createSpreadsheet({ rows: 2, columns: 2 });
  function Inspector() {
    return <output>{address(useEditorState().selection)}</output>;
  }
  flushSync(() =>
    root.render(
      <DattamProvider editor={editor}>
        <Grid />
        <Inspector />
      </DattamProvider>,
    ),
  );
  const cells = host.querySelectorAll("td");
  flushSync(() => {
    cells[2].click();
    key(cells[2], "ArrowRight");
  });
  expect(host.querySelector("output")?.textContent).toBe("B2");
  for (const end of ["Escape", "Enter"]) {
    key(cells[3], "X");
    flushSync(() => key(host.querySelector("textarea")!, end));
    expect(readCell(editor.getState(), { row: 1, column: 1 })).toBe(
      end === "Escape" ? "" : "X",
    );
  }
  root.unmount();
});
test("prebuilt editors mount independently", () => {
  const host = document.createElement("div");
  const root = createRoot(host);
  flushSync(() =>
    root.render(
      <>
        <Spreadsheet initialConfig={{ initialData: [["Hello"]] }} />
        <DataGrid initialConfig={config} />
      </>,
    ),
  );
  expect(
    Array.from(
      host.querySelectorAll("[aria-selected]"),
      (td) => td.textContent,
    ),
  ).toEqual(["Hello", "Tea"]);
  root.unmount();
});

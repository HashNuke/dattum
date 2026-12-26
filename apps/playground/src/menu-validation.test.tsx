// @vitest-environment jsdom
import { renderToString } from "react-dom/server";
import { expect, it, vi } from "vitest";
import {
  createSpreadsheet,
  createWorkbook,
  createWorkbookPresenter,
  type MenuChoiceCommand,
} from "@dattam/core";
import { WorksheetGrid } from "@dattam/react";

it("validates the host commands on render before wrapping their callbacks", () => {
  const p = createWorkbookPresenter(
    createSpreadsheet({
      workbook: createWorkbook([{ name: "Sheet", id: "s" }]),
    }),
  );
  const command = {
    id: "paper",
    label: "Paper",
    choices: [{ key: "a4", label: "A4" }],
    current: () => undefined,
    choose: vi.fn(),
  };
  const render = (item: unknown) =>
    renderToString(
      <WorksheetGrid
        presenter={p}
        rows={1}
        columns={1}
        menus={{
          ribbon: [{ label: "Layout", items: ["paper"] }],
          commands: [item as MenuChoiceCommand],
        }}
      />,
    );
  expect(render(command)).toBeTruthy();
  for (const extra of [
    { choose: null },
    { current: 1 },
    { run: vi.fn() },
    { pressed: vi.fn() },
  ])
    expect(() => render({ ...command, ...extra })).toThrow(/choice/i);
  p.dispose();
});

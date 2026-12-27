// @vitest-environment jsdom
import { it, expect, vi } from "vitest";
import { createRoot } from "react-dom/client";
import { flushSync } from "react-dom";
import { createWorkbook } from "@dattam/core";
import { readLocalXlsx } from "./local-xlsx";
import { Downloads } from "./WorkbookPanel";
import { save } from "./save";
vi.mock("./save", () => ({ save: vi.fn() }));

it("retains the original and resets pending choices on cancellation, failure and same-name replacement", async () => {
  const host = document.createElement("div");
  document.body.append(host);
  const root = createRoot(host);
  const original = new ArrayBuffer(4);
  const file = {
    name: "workbook.xlsx",
    size: 4,
    arrayBuffer: async () => original,
  } as File;
  const workbook = createWorkbook([{ name: "Tea", id: "s" }]);
  const write = vi
    .fn()
    .mockRejectedValueOnce(Error("Cannot write"))
    .mockImplementationOnce(
      (_book, options) =>
        new Promise((_, reject) =>
          options.signal.addEventListener("abort", () =>
            reject(Error("abort")),
          ),
        ),
    )
    .mockReturnValueOnce(new Promise(() => {}));
  async function open(blocked: string[] = []) {
    return readLocalXlsx(
      file,
      {
        inputLimit: 100,
        exportXlsx: write,
        importXlsx: async () => ({
          workbook,
          dialect: "strict",
          declaration: "strict",
          edition: "unknown",
          warnings: [],
          blocked,
          observedParts: [],
          decodeMs: 0,
          deliveryMs: 0,
        }),
      },
      new AbortController().signal,
      () => {},
    );
  }
  const button = (label: string) =>
    [...host.querySelectorAll("button")].find((b) => b.textContent === label)!;
  const click = (label: string) => flushSync(() => button(label).click());
  const first = await open(),
    second = await open(["table"]);
  try {
    flushSync(() => root.render(<Downloads session={first} />));
    click("Download data-only copy");
    expect(host.querySelector(".copy-loss")?.textContent).toContain(
      "row heights",
    );
    const choice = host.querySelector<HTMLInputElement>(
      'input[value="strict"]',
    );
    expect(choice).toBeTruthy();
    flushSync(() => choice!.click());
    button("Confirm download").focus();
    click("Confirm download");
    await vi.waitFor(() => expect(host.textContent).toContain("Cannot write"));
    expect(document.activeElement).toBe(button("Confirm download"));
    expect(write.mock.calls[0][1]).toMatchObject({
      mode: "data-only",
      dialect: "strict",
      blocked: [],
    });
    expect(choice!.checked).toBe(true);
    click("Confirm download");
    expect(choice!.disabled).toBe(true);
    expect(document.activeElement).toBe(button("Cancel export"));
    click("Cancel export");
    await vi.waitFor(() =>
      expect(host.textContent).toContain("Export cancelled"),
    );
    expect(document.activeElement).toBe(button("Confirm download"));
    expect(write.mock.calls[1][1].signal.aborted).toBe(true);
    expect(save).not.toHaveBeenCalled();
    click("Confirm download");
    flushSync(() => root.render(<Downloads session={second} />));
    await vi.waitFor(() => expect(host.querySelector("fieldset")).toBeNull());
    expect(write.mock.calls[2][1].signal.aborted).toBe(true);
    expect(button("Download data-only copy").disabled).toBe(true);
    click("Download original");
    expect(save).toHaveBeenCalledOnce();
    expect(save).toHaveBeenCalledWith(original, "original.xlsx");
  } finally {
    root.unmount();
    host.remove();
    first.presenter.dispose();
    second.presenter.dispose();
  }
});

// @vitest-environment jsdom
import { expect, it, vi, afterEach } from "vitest";
import { StrictMode } from "react";
import { createRoot } from "react-dom/client";
import { flushSync } from "react-dom";
import { createFeedback, type ConfirmationRequest } from "@dattum/core";
import { ConfirmationDialog } from "./ConfirmationDialog";

const dialogPrototype = HTMLDialogElement.prototype;
afterEach(() => {
  Reflect.deleteProperty(dialogPrototype, "showModal");
  Reflect.deleteProperty(dialogPrototype, "close");
  document.body.replaceChildren();
});

function open(fail = false, mute = true, onWithdraw?: () => void) {
  // jsdom provides HTMLDialogElement without the native modal methods.
  dialogPrototype.showModal = function (this: HTMLDialogElement) {
    if (fail) throw Error("Not mounted");
    this.open = true;
  };
  dialogPrototype.close = function (this: HTMLDialogElement) {
    this.open = false;
    this.dispatchEvent(new Event("close"));
  };
  const host = document.body.appendChild(document.createElement("section"));
  const root = createRoot(host);
  let request!: ConfirmationRequest<number>;
  const dismiss = vi.fn();
  const feedback = createFeedback<number>({
    present: (current) => {
      request = current;
    },
    dismiss,
  });
  const result = feedback.confirm({
    title: "Remove data?",
    message: "Affects three cells",
    action: "Remove",
    detail: 3,
    muteLabel: mute ? "Skip for 5 minutes" : undefined,
  });
  flushSync(() =>
    root.render(
      <StrictMode>
        <ConfirmationDialog request={request} onWithdraw={onWithdraw} />
      </StrictMode>,
    ),
  );
  const dialog = host.querySelector("dialog")!;
  const button = (label: string) =>
    Array.from(dialog.querySelectorAll("button")).find(
      (el) => el.textContent === label || el.ariaLabel === label,
    )!;
  return { feedback, root, result, dialog, button, dismiss };
}

it.each(["close", "cancel", "Cancel", "Close", "unmount", "failure"])(
  "settles once on %s including React strict lifecycle",
  async (cause) => {
    const { root, feedback, result, dialog, button, dismiss } = open(
      cause === "failure",
    );
    if (cause !== "failure") {
      await Promise.resolve();
      expect(dismiss).not.toHaveBeenCalled();
      expect(document.activeElement).toBe(button("Cancel"));
      expect(
        document.getElementById(dialog.getAttribute("aria-labelledby")!)
          ?.textContent,
      ).toBe("Remove data?");
      expect(
        document.getElementById(dialog.getAttribute("aria-describedby")!)
          ?.textContent,
      ).toContain("Affects three cells");
      if (cause === "close") dialog.close();
      else if (cause === "cancel")
        dialog.dispatchEvent(new Event("cancel", { cancelable: true }));
      else if (cause === "unmount") root.unmount();
      else button(cause).click();
    }
    expect(await result).toBe("cancel");
    if (cause !== "unmount") root.unmount();
    feedback.dispose();
    expect(dismiss).toHaveBeenCalledTimes(1);
  },
);

it.each([
  [true, true, "mute"],
  [true, false, "accept"],
  [false, false, "accept"],
] as const)(
  "offers suppression %s, checked %s",
  async (canMute, check, expected) => {
    const { root, feedback, result, dialog, button, dismiss } = open(
      false,
      canMute,
    );
    const input = dialog.querySelector("input");
    expect(!!input).toBe(canMute);
    if (check) input!.click();
    button("Remove").click();
    expect(await result).toBe(expected);
    expect(dialog.open).toBe(false);
    root.unmount();
    feedback.dispose();
    expect(dismiss).toHaveBeenCalledTimes(1);
  },
);

it("starts a replacement decision at the top without carrying an earlier opt-in", async () => {
  const { root, feedback, result, dialog, button } = open();
  dialog.querySelector("input")!.click();
  // Like native Chromium, ignore scroll writes when a display:none dialog
  // has no layout box. jsdom would otherwise accept them while closed.
  for (const node of [dialog, dialog.querySelector("div")!]) {
    let offset = 50;
    Object.defineProperty(node, "scrollTop", {
      get: () => offset,
      set: (n: number) => {
        if (dialog.open) offset = n;
      },
    });
  }
  button("Cancel").click();
  expect(await result).toBe("cancel");
  const answer = vi.fn();
  const request: ConfirmationRequest<number> = {
    title: "Clear?",
    message: "New target",
    detail: 5,
    action: "Clear",
    muteLabel: "Skip again",
    answer,
  };
  flushSync(() =>
    root.render(
      <StrictMode>
        <ConfirmationDialog request={request} />
      </StrictMode>,
    ),
  );
  expect(dialog.querySelector("input")!.checked).toBe(false);
  expect(dialog.querySelector("div")!.scrollTop).toBe(0);
  expect(dialog.scrollTop).toBe(0);
  button("Clear").click();
  expect(answer.mock.calls[0]).toEqual(["accept"]);
  root.unmount();
  feedback.dispose();
});

it.each(["withdraw", "normal", "other target", "new dialog"])(
  "restores focus only for an unanswered dialog removed with focus inside during %s",
  async (cause) => {
    const restore = vi.fn();
    const { root, feedback, result, button } = open(false, false, restore);
    const target = document.body.appendChild(document.createElement("button"));
    if (cause === "other target") target.focus();
    if (cause === "normal") button("Cancel").click();
    root.unmount();
    if (cause === "new dialog") target.focus();
    await result;
    await Promise.resolve();
    expect(restore).toHaveBeenCalledTimes(cause === "withdraw" ? 1 : 0);
    feedback.dispose();
  },
);

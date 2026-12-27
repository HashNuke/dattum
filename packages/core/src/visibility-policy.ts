import type { SheetDelta } from "./changes.js";
import { isVisible, type Worksheet } from "./workbook.js";

/** A refusal while changing worksheet visibility. Keep the current view and
 * offer the recovery in the message. An inaccessible worksheet has the same
 * response as a missing ID. Host validators may throw their own errors.
 * @example
 * if (error instanceof SheetVisibilityError && error.code === "pending") {
 *   // Let the user finish the draft and make a fresh request.
 * }
 */
export class SheetVisibilityError extends Error {
  constructor(
    readonly code: "stale" | "unavailable" | "last-visible" | "pending",
  ) {
    super(
      {
        stale: "The workbook changed. Choose a sheet again.",
        unavailable: "This worksheet action is unavailable.",
        "last-visible":
          "Keep one worksheet visible. Add or show another sheet first.",
        pending: "Finish or cancel the pending edit, address or paste first.",
      }[code],
    );
    this.name = "SheetVisibilityError";
  }
}

/** Check the exact physical target on both forward edits and history replay.
 * Prefer the nearest previous visible tab. Only search forward if there is
 * no earlier tab. Show leaves every current selection where it is. */
export function checkVisibility(
  sheets: readonly Worksheet[],
  delta: Extract<SheetDelta, { action: "visibility" }>,
) {
  const { id, index, name, previous, value } = delta;
  const target = sheets[index];
  if (
    !Number.isInteger(index) ||
    !target ||
    target.id !== id ||
    target.name !== name ||
    (target.visibility ?? "visible") !== previous ||
    !(
      (previous === "hidden" && value === "visible") ||
      (previous === "visible" && value === "hidden")
    )
  )
    throw new SheetVisibilityError("unavailable");
  if (value === "visible") return;
  for (let i = index - 1; i >= 0; i--)
    if (isVisible(sheets[i])) return sheets[i].id;
  for (let i = index + 1; i < sheets.length; i++)
    if (isVisible(sheets[i])) return sheets[i].id;
  throw new SheetVisibilityError("last-visible");
}

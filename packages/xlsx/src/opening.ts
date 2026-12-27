import type { SaxesTagNS } from "saxes";
import type { Workbook } from "@dattum/core";
import type { XlsxImport } from "./index.js";
import { InputIssue } from "./input-issue.js";

/** Only XML whitespace is collapsible in an unsignedInt. Number alone
 * would accept empty, fractional and hexadecimal attribute spellings. */
export function tabIndex(raw: string) {
  return /^[\t\n\r ]*[+-]?\d+[\t\n\r ]*$/.test(raw) ? Number(raw) : NaN;
}

const messages = {
  invalid: "The saved opening tab is invalid. The first sheet opens instead.",
  multiple: "Only the first workbook window is shown.",
  selection:
    "Only the opening sheet is selected. Edits affect one sheet at a time.",
};

/** Collect the effective view only. activeTab indexes the workbook's
 * physical sheet order. Neither the relationship list nor firstSheet
 * identifies the active tab. Worksheet flags can select a group, but the
 * start part wins a conflict (ECMA-376 Part 1 §18.3.1.87). */
export function openingView() {
  let containers = 0,
    views = 0,
    position: number | undefined;
  const selection = new Map<string, boolean>();
  return {
    workbook(path: string, { attributes }: SaxesTagNS) {
      if (path === "workbook/bookViews") containers++;
      if (path !== "workbook/bookViews/workbookView") return;
      views++;
      if (views !== 1) return;
      if ((attributes.visibility?.value ?? "visible") !== "visible")
        throw new InputIssue("unsupported", "Unsupported workbook window");
      if (attributes.activeTab) position = tabIndex(attributes.activeTab.value);
    },
    sheet(id: string, { attributes }: SaxesTagNS) {
      if (tabIndex(attributes.workbookViewId?.value) !== 0) return;
      // The last definition for this window replaces all earlier flags.
      if (attributes.tabSelected)
        selection.set(
          id,
          /^(1|true)$/.test(attributes.tabSelected.value.trim()),
        );
      else selection.delete(id);
    },
    resolve(
      { sheets }: Workbook,
      warnings: Set<string>,
    ): Pick<XlsxImport, "activeSheetId" | "openingIssue"> {
      let current = sheets[position ?? 0];
      let issue: XlsxImport["openingIssue"];
      // A caller can branch on the most important limitation and still
      // present all of the warnings when several conditions coincide.
      function warn(reason: keyof typeof messages) {
        issue ??= reason;
        warnings.add(messages[reason]);
      }
      if (!current || containers > 1 || (containers && !views)) {
        warn("invalid");
        current = sheets[0];
      }
      if (views > 1) warn("multiple");
      for (const [id, selected] of selection) {
        if ((id === current.id) !== selected) warn("selection");
      }
      return {
        ...(issue && { openingIssue: issue }),
        ...(position !== undefined &&
          issue !== "invalid" && { activeSheetId: current.id }),
      };
    },
  };
}

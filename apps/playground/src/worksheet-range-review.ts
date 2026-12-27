import { parseAddress, sheetLabels, visibleSheets } from "@dattum/core";
import type { XlsxSheetDimension } from "@dattum/xlsx";
import type { ImportedSession } from "./local-xlsx";

const invalid = {
  malformed: "The file does not give a readable cell range.",
  duplicate: "The file lists more than one range for this sheet.",
  misplaced: "The range appears out of order in the file.",
};

function details({ declaration, cellRecords, outside }: XlsxSheetDimension) {
  if (declaration.status === "invalid") return invalid[declaration.reason];
  if (declaration.status === "absent" || !cellRecords) return;
  if (outside)
    return outside.kind === "blank"
      ? outside.address + " is a blank cell outside the saved range."
      : outside.address + " contains data outside the saved range.";
  if (cellRecords !== declaration.ref)
    return "Formatting can extend beyond the cell records.";
}

/** Present only the active sheet's source facts. The application opens
 * imports for scalar edits, without row remapping. Keep the report after
 * an edit but stop offering original coordinates as live destinations. */
export function originalRangeReview(
  session: ImportedSession,
  state = session.presenter.getSnapshot(),
) {
  const { sheetDimensions, presenter, workbook } = session;
  if (
    !sheetDimensions ||
    presenter.isDisposed() ||
    presenter.getSnapshot() !== state ||
    session.source.getWorkbook() !== state.book
  )
    return;
  const sheets = visibleSheets(state.book);
  const selected = sheets.find((sheet) => sheet.id === state.sheetId);
  if (!selected) return;
  const report = sheetDimensions.find((entry) => entry.sheetId === selected.id);
  if (!report) return;
  const { declaration, cellRecords, outside } = report;
  const original =
    (state.book.contentRevision ?? state.book.revision) ===
    (workbook.contentRevision ?? workbook.revision);
  const target = outside?.address;
  return {
    name: sheetLabels(sheets)(selected),
    initiallyOpen: !!outside || declaration.status === "invalid",
    saved:
      declaration.status === "valid"
        ? declaration.ref
        : declaration.status === "absent"
          ? "Not saved"
          : "Invalid",
    records: cellRecords ?? "None",
    detail: details(report),
    target,
    goTo:
      target && original && state.mode === "navigate"
        ? (current: ImportedSession) => {
            if (
              current !== session ||
              presenter.isDisposed() ||
              presenter.getSnapshot() !== state
            )
              return false;
            try {
              // Accept only a local cell, even from a host-provided adapter.
              const at = parseAddress(target);
              return !!presenter.navigate(state, {
                kind: "range",
                sheetId: state.sheetId,
                anchor: at,
                extent: at,
              });
            } catch {
              // A newer workbook revision can precede its presenter notification.
              return false;
            }
          }
        : undefined,
  };
}

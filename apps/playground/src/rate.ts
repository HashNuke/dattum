import {
  formatNumber,
  type RecordPresenter,
  type StrictColumn,
} from "@dattam/core";

/** A fraction is a number in [0, 1]. Its display format belongs to the host. */
export const rateColumn = {
  field: "rate",
  title: "Rate",
  type: "number",
  min: 0,
  max: 1,
  nullable: true,
} as const satisfies StrictColumn;

/**
 * Display rates as percentages on this view. The editor and numeric sort
 * keep using fractions. For a strict paste use raw copy, since displayed
 * percentage strings fail the number validator.
 * @returns Remove this registration to restore General.
 */
export function showRates(view: RecordPresenter) {
  return view.formatters.register(
    { field: rateColumn.field },
    ({ value, locale }) =>
      typeof value === "number" ? formatNumber(value, "0.0%", { locale }) : "",
  );
}

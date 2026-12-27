// @ts-check

/** Trusted JavaScript callbacks installed by the embedding application.
 * @satisfies {Record<string, import("@dattum/core").CellFormatter>}
 */
export const stockFormatters = {
  units: ({ value, context }) => value + " " + context.unit,
  currency: ({ value, locale }) =>
    new Intl.NumberFormat(locale, {
      style: "currency",
      currency: "USD",
    }).format(Number(value)),
  markup: ({ value }) => "<b>" + value + "</b>",
  throw: () => {
    throw new Error("Intentional formatter failure");
  },
};

/** @type {import("@dattum/core").CellFormatter} */
export const reserved = ({ value }) => "Reserved · " + value;

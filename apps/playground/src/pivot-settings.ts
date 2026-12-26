import type {
  PivotDefinition,
  PivotKey,
  WorksheetPivotField,
} from "@dattam/core";

/** Initial arrangement only. The user can change every grouping and the measure. */
export function initialPivot(
  fields: readonly WorksheetPivotField[],
): PivotDefinition {
  const numbers = fields.filter((f) => f.type === "number");
  const measure =
    numbers.find((f) => f.label === "Amount") ?? numbers.at(-1) ?? fields[2];
  const [row, column] = fields.filter((f) => f !== measure);
  return {
    row: row.label,
    column: column.label,
    value: measure.label,
    aggregate: measure.type === "number" ? "sum" : "count",
  };
}

/** Keep typed keys independent from option text, including rounded or visually identical values. */
export function choiceLabels(
  values: readonly PivotKey[],
  label: (value: PivotKey) => string,
  offset = 0,
) {
  const labels = values.map((value) =>
    label(value).replace(/\s+/gu, " ").trim(),
  );
  if (new Set(labels).size === labels.length) return labels;
  return labels.map((text, i) => {
    const raw = values[i];
    return (
      offset +
      i +
      1 +
      " · " +
      text +
      (typeof raw === "number" ? " (" + raw + ")" : "")
    );
  });
}

import { readTableSnapshot, type Workbook } from "@dattum/core";

/** Compare the trusted demo with the file it just created. Use worksheet
 * order because view filters omit records and local IDs change on import.
 * Do not evaluate an arbitrary uploaded workbook on this path. */
export function verifySales(original: Workbook, reopened: Workbook) {
  const before = readTableSnapshot(original, "SalesData");
  const after = readTableSnapshot(reopened, "SalesData");
  const fields = before.table.fields;
  const amount = fields.indexOf("Amount");
  if (
    amount < 0 ||
    after.table.fields.length !== fields.length ||
    fields.some((name, i) => name !== after.table.fields[i]) ||
    after.records.length !== before.records.length ||
    after.table.sheetId !== reopened.sheets[0].id ||
    after.table.column !== before.table.column ||
    after.table.product?.field !== "Amount"
  )
    throw Error("The reopened sales table has a different layout.");
  let total = 0;
  for (const [i, record] of after.records.entries()) {
    const expected = before.records[i];
    const value = record.values[amount];
    if (
      expected.row !== record.row ||
      typeof value !== "number" ||
      record.values.some((cell, j) => cell !== expected.values[j])
    )
      throw Error(
        "The reopened sales table differs at row " + (expected.row + 1) + ".",
      );
    total += value;
  }
  if (!Number.isFinite(total)) throw Error("The sales total is too large.");
  return { rows: after.records.length, total };
}

import {
  createSpreadsheet,
  createTableSource,
  buildPivot,
  createAgentWriter,
  type Workbook,
} from "@dattam/core";
/** Recalculate through each participant's accepted snapshot. No transmitted totals. */
export function salesReport(book: Workbook) {
  const source = createTableSource(
    createSpreadsheet({ workbook: book }),
    "SalesData",
  );
  try {
    const input = source.read();
    return {
      first: input.records[0].values[4],
      pivot: buildPivot(input, {
        row: "Region",
        column: "Product",
        value: "Amount",
        aggregate: "sum",
      }),
    };
  } finally {
    source.dispose();
  }
}
/** Validate in isolation. Only the room authority can publish the reviewed literal. */
export function correction(
  base: Workbook,
  value: number,
  permission: () => boolean,
  version: () => number,
) {
  if (!Number.isInteger(value) || value < 0 || value > 9999)
    throw Error("Enter whole units from 0 to 9999");
  const editor = createSpreadsheet({ workbook: base });
  const source = createTableSource(editor, "SalesData");
  const table = source.binding();
  const expected = Number(source.read().records[0].values[2]);
  source.dispose();
  if (value === expected) throw Error("Choose a different quantity");
  const writer = createAgentWriter(
    { editor, table },
    {
      actor: "Sales assistant",
      version,
      row: (r) => r === 1,
      field: (f) => f === "Units",
      write: permission,
    },
  );
  const review = writer.preview({
    version: 1,
    transactionId: "correct-c2",
    baseRevision: base.revision,
    operations: [{ row: 1, field: "Units", expected, value }],
  });
  if (!review.ok || review.code !== "review")
    throw Error("Agent permission denied");
  return {
    label: "C2 · " + expected + " → " + value + " · revision " + base.revision,
    approve(current: Workbook) {
      if (current.revision !== base.revision)
        throw Error("Proposal stale. Preview again.");
      const result = writer.commit(review.token);
      if (!result.ok)
        throw Error(
          result.code === "permission_denied"
            ? "Agent permission changed"
            : "Preview expired. Preview again.",
        );
      return value;
    },
  };
}

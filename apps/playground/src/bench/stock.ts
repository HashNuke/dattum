import { createWorkbook } from "@dattum/core";
import { hash } from "./scenarios.ts";

/** One-based source shared with the XLSX workload. The last populated column is AZ. */
export function stockRow(n: number) {
  return ["item-" + n, n, Boolean(n % 2), n * 3] as const;
}
export function stock(rows: number) {
  let digest = hash("stock-wide-v1:42:A,B,C,AZ");
  function* cells() {
    for (let row = 0; row < rows; row++) {
      const values = stockRow(row + 1);
      digest = hash(JSON.stringify(values), digest);
      for (const [index, column] of [0, 1, 2, 51].entries())
        yield { row, column, value: values[index] };
    }
  }
  const workbook = createWorkbook([{ id: "s", name: "Stock", cells: cells() }]);
  return { workbook, inputDigest: digest.toString(16) };
}

import { flatObservation, type Expectation } from "./flat-comparison.js";
import type { Scenario } from "./grid.js";
import { observe, type Projection } from "./scoring.js";

/** Only eligible addresses reach the native extractor. Preserve that order
 * when joining each expectation to the matching sheet of the resaved XLSX. */
export function inspectFlat(
  view: Projection,
  rows: Scenario[],
  answers: Expectation[],
) {
  if (rows.length !== answers.length)
    throw Error("Incomplete Calc expectations");
  const sheets = new Map(
    view.sheets.map((s) => [
      s.name,
      {
        cells: new Map(s.cells),
        arrays: new Set([
          ...s.followers,
          ...s.arrays.map((r) => r.split(":")[0]),
        ]),
      },
    ]),
  );
  const readings = observe(view, rows);
  return rows.map(({ sheet, ref, excelValue }, i) => {
    const copy = sheets.get(sheet);
    const b = "B" + ref.slice(1);
    return flatObservation(answers[i], {
      cell: copy?.cells.get(ref),
      b: copy?.arrays.has(b) ? undefined : copy?.cells.get(b),
      array: copy?.arrays.has(ref) ?? false,
      reading: readings[i],
      excel: excelValue,
    });
  });
}

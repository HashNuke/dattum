import { address, type Cell } from "./index.js";
import { formulaSession } from "./formula-session.js";
import type { Calculation } from "./calculation.js";
import type { MenuContext, MenuCommand, MenuGroup } from "./menus.js";
import { intersects } from "./layout.js";
import { tableAt } from "./tables.js";
import type { FormulaCell } from "@dattum/formulas";
import { readStoredCell } from "./workbook.js";

type State = MenuContext["snapshot"];
const limit = 10000;

// Only mark a known input problem at its source. Validation, calculation and
// commit failures must retain their original error and severity.
function guidance(message: string) {
  return Object.defineProperty(Error(message), "severity", {
    value: "warning",
  });
}
const unverified = "Cannot verify these formula inputs. Select a smaller list.";

// Follow only upstream edges that contribute to the total. An unrelated
// unresolved owner or conditional rule cannot make this check inconclusive.
// Charge each rectangle before visiting cells, including mostly blank ranges.
function checkInputs(
  state: State,
  calculation: Calculation,
  inputs: FormulaCell[],
  target: FormulaCell,
) {
  if (!inputs.length) return;
  const inspector = calculation.dependencies();
  const visited = new Set<string>();
  let remaining = limit;
  for (const at of inputs) {
    const key = JSON.stringify([at.sheetId, at.row, at.column]);
    if (visited.has(key)) continue;
    visited.add(key);
    const page = inspector.precedents(at, state.revision);
    if (page.incomplete || page.truncated) throw guidance(unverified);
    for (const { area } of page.matches) {
      const { sheetId, top, bottom, left, right } = area;
      if (
        sheetId === target.sheetId &&
        target.row >= top &&
        target.row <= bottom &&
        target.column >= left &&
        target.column <= right
      )
        throw guidance(
          "Circular reference. Choose an output outside the inputs’ dependencies.",
        );
      remaining -= (bottom - top + 1) * (right - left + 1);
      if (remaining < 0) throw guidance(unverified);
      const sheet = state.book.sheets.find((s) => s.id === sheetId)!;
      for (let row = top; row <= bottom; row++)
        for (let column = left; column <= right; column++) {
          const value = readStoredCell(sheet, { row, column });
          if (typeof value === "object" && "formula" in value)
            inputs.push({ sheetId, row, column });
        }
    }
  }
}

function plan(state: State, calculation: Calculation) {
  const { book, sheetId, range } = state;
  const sheet = book.sheets.find((s) => s.id === sheetId)!;
  const { row, column, rows, columns } = range;
  const size = rows * columns;
  const inputs: FormulaCell[] = [];
  const over = "Select at most 10,000 numbers for AutoSum.";
  if (size > limit) throw guidance(over);
  if (rows > 1 && columns > 1)
    throw guidance("Select a single row or column of numbers.");
  function numeric(at: Cell) {
    const value = readStoredCell(sheet, at);
    if (typeof value === "object") {
      if (!("formula" in value) || value.cached !== undefined)
        throw guidance("AutoSum cannot use an error or cached result.");
      const owner = { sheetId, ...at };
      if (typeof calculation.read(owner) !== "number")
        throw guidance("AutoSum needs numeric formula results.");
      inputs.push(owner);
      return true;
    }
    return typeof value === "number";
  }
  let first: Cell = { row, column },
    last: Cell = { row: row + rows - 1, column: column + columns - 1 };
  const target = { sheetId, row, column };
  function checkOutput() {
    if (readStoredCell(sheet, target) !== undefined)
      throw guidance(
        address(target) +
          " already contains data. Choose an empty output cell for AutoSum.",
      );
  }
  if (size === 1) {
    checkOutput();
    const above = row > 0 && numeric({ row: row - 1, column });
    const left = column > 0 && numeric({ row, column: column - 1 });
    if (above && left)
      throw guidance("Numbers on both sides. Select the row or column to add.");
    if (!above && !left)
      throw guidance(
        "Select numbers or an empty cell below or to the right of them.",
      );
    const previous = (offset: number) => ({
      row: row - (above ? offset : 0),
      column: column - (above ? 0 : offset),
    });
    first = last = previous(1);
    for (let i = 2; i <= (above ? row : column); i++) {
      const next = previous(i);
      if (!numeric(next)) break;
      if (i > limit) throw guidance(over);
      first = next;
    }
  } else {
    if (rows > 1) target.row += rows;
    else target.column += columns;
    if (target.row >= 1048576 || target.column >= 16384)
      throw guidance("No room for a total at the edge of the worksheet.");
    for (let i = 0; i < size; i++) {
      if (
        !numeric({
          row: row + (rows > 1 ? i : 0),
          column: column + (columns > 1 ? i : 0),
        })
      )
        throw guidance("Select a continuous list of numbers without gaps.");
    }
    checkOutput();
  }
  const area = {
    ...first,
    rows: target.row - first.row + 1,
    columns: target.column - first.column + 1,
  };
  if (
    book.layout?.some(
      (m) => m.kind === "merge" && m.sheetId === sheetId && intersects(m, area),
    )
  )
    throw guidance("AutoSum cannot include merged cells.");
  if (tableAt(book, sheetId, target))
    throw guidance("Choose an output outside the table.");
  checkInputs(state, calculation, inputs, target);
  return {
    target,
    source: "SUM(" + address(first) + ":" + address(last) + ")",
  };
}

/**
 * Compose AutoSum and Show Formulas in a menu or ribbon. AutoSum rejects
 * correctable selection problems with an Error carrying a read-only
 * `severity: "warning"` property. Other errors propagate unchanged.
 * Both require an authored formula presenter. AutoSum writes one formula in a blank cell,
 * reviewing up to 10,000 inputs and 10,000 upstream coordinates. Select a
 * numeric row or column to put the total immediately after it, or select a
 * blank cell with one unambiguous numeric run above or to the left.
 * Show Formulas only affects this view. Copy and history are unchanged.
 * @example
 * ```ts
 * const tools = formulaTools();
 * const menus = {ribbon:[tools.group], commands:tools.commands};
 * ```
 */
export function formulaTools(): {
  group: MenuGroup;
  commands: readonly MenuCommand[];
} {
  const enabled = ({ snapshot }: MenuContext) => snapshot.canEditFormulas;
  const commands: MenuCommand[] = [
    {
      id: "autoSum",
      label: "AutoSum",
      enabled: (ctx) =>
        enabled(ctx) && !ctx.snapshot.wholeColumns && !ctx.snapshot.wholeRows,
      run({ presenter, snapshot }) {
        const session = formulaSession(presenter, snapshot);
        const output = session.protect(() => {
          const { target, source } = plan(snapshot, session.calculation);
          session.entry.applyFormula(snapshot.revision, target, source);
          return target;
        });
        const after = presenter.getSnapshot();
        // A listener can legitimately navigate or start editing after publication.
        if (
          output &&
          after.revision === snapshot.revision + 1 &&
          after.sheetId === snapshot.sheetId &&
          after.mode === "navigate" &&
          after.selection === snapshot.selection &&
          after.extent === snapshot.extent
        )
          presenter.select(output);
      },
    },
    {
      id: "showFormulas",
      label: "Show Formulas",
      enabled,
      pressed: ({ snapshot }) => snapshot.showFormulas,
      run({ presenter, snapshot }) {
        formulaSession(presenter, snapshot).toggle();
      },
    },
  ];
  return {
    group: { label: "Formulas", items: commands.map((cmd) => cmd.id) },
    commands,
  };
}

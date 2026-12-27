import { cellArea } from "./dependencies.js";
import type { LineDeletion } from "./delete-references.js";
import { parseFormula } from "@dattum/formulas";
import { dynamicCalls, resolve, type Area } from "@dattum/formulas/operations";
import { spatial } from "./spatial.js";
import {
  permit,
  structuralWriteLimit,
  type ReferencePolicy,
} from "./structural.js";
import { storedCells, type Workbook } from "./workbook.js";

type Owner = { area: Area; source: string };

/** A changed SUM can invalidate a cache on another sheet even when the
 * cached formula itself has identical source and coordinates. Only build
 * this index for workbooks containing caches. Treat a dynamic address on
 * a cache's path as uncertain. Never re-evaluate or silently drop a cache. */
export function checkDeletionCaches(
  book: Workbook,
  lines: LineDeletion,
  policy?: ReferencePolicy,
) {
  const owners: Owner[] = [],
    pending: Owner[] = [];
  let remaining = structuralWriteLimit;
  function visit(count = 1) {
    remaining -= count;
    if (remaining < 0)
      throw Error("Too many cached formula dependencies to verify deletion.");
  }
  for (const sheet of book.sheets) {
    for (const { row, column, value } of storedCells(sheet)) {
      if (typeof value !== "object" || !("formula" in value)) continue;
      visit();
      const owner = {
        area: cellArea({ row, column, sheetId: sheet.id }),
        source: value.formula,
      };
      owners.push(owner);
      if (value.cached !== undefined) {
        permit(policy, { sheetId: sheet.id, row, column }, "read");
        pending.push(owner);
      }
    }
  }
  const search = spatial(owners);
  const seen = new Set(pending);
  const end = lines.axis === "row" ? "bottom" : "right";
  const blocked = () => {
    throw Error("Deletion could invalidate a cached formula.");
  };
  while (pending.length) {
    const { source, area } = pending.pop()!;
    // The main scan has already checked syntax and resolved every sheet.
    const parsed = parseFormula(source);
    if (dynamicCalls(parsed)) blocked();
    for (const ref of parsed.references) {
      visit();
      const target = resolve(book, area.sheetId, ref)!;
      if (target.sheetId === lines.sheetId && target[end] >= lines.start)
        blocked();
      // Walk only stored formula owners inside the span, including on a
      // whole column. A shared node (or a cycle) needs only one visit.
      for (const owner of search(target, visit)) {
        if (!seen.has(owner)) {
          const { sheetId, top: row, left: column } = owner.area;
          permit(policy, { sheetId, row, column }, "read");
          seen.add(owner);
          pending.push(owner);
        }
      }
    }
  }
}

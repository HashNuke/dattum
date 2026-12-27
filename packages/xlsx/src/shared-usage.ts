import { cellLimit } from "./limit.js";
import type { Workbook } from "@dattum/core";
import type { ValueChanges } from "./preserve-changes.js";
import type { preservationGraph } from "./preserve-package.js";
import { preserveSheet } from "./preserve-sheet.js";
import { changeXml, requireProfile } from "./preserve-xml.js";
import type { Parts } from "./xml.js";

/** Only text edits need a reference census. A sheet's physical cells and
 * the sparse workbook are compared in lockstep by preserveSheet. A single
 * index can have both edited and untouched owners on different sheets. */
export function sharedUsage(
  parts: Parts,
  book: Workbook,
  graph: ReturnType<typeof preservationGraph>,
  styles: number,
  changes?: ValueChanges,
) {
  const source = new Map<number, string>(),
    wanted = new Set<string>();
  const ordinals: number[] = [];
  let text = 0,
    changed = false;
  function observe(index: number | undefined, value: string, next?: string) {
    const ordinal = text++;
    if (index === undefined) return;
    requireProfile(
      !source.has(index) || source.get(index) === value,
      "package",
    );
    source.set(index, value);
    wanted.add(next ?? value);
    ordinals.push(ordinal);
    if (next !== undefined) changed = true;
  }
  const dimensions = observeSheets(
    parts,
    book,
    graph,
    styles,
    observe,
    changes,
  );
  return {
    source,
    wanted,
    ordinals,
    changed,
    references: ordinals.length,
    dimensions,
  };
}

/** Recheck the physical sequence against the reopened sparse workbook.
 * The no-op observer selects the read-only path without building a shared
 * text index when only worksheet ranges need checking. */
export function observeSheets(
  parts: Parts,
  book: Workbook,
  graph: ReturnType<typeof preservationGraph>,
  styles: number,
  observe: (
    index: number | undefined,
    value: string,
    next?: string,
  ) => void = () => {},
  changes?: ValueChanges,
) {
  return graph.sheets.map(({ path }, index) => {
    const sheet = book.sheets[index];
    // The normal decoder already checked the index. The subsequent physical
    // table walk checks each referenced item and the exact population.
    return preserveSheet(
      { styles, strings: cellLimit, observe },
      parts.get(path)!,
      graph.profile,
      sheet,
      changes?.get(sheet.id),
    ).dimension;
  });
}

/** Decide whether to build a table-wide index without retaining any
 * individual XML records. Only sheets with changed text need this probe.
 * The full physical pass still validates all types and coordinates. */
export function changesSharedText(
  parts: Parts,
  book: Workbook,
  graph: ReturnType<typeof preservationGraph>,
  changes: ValueChanges,
) {
  for (const [i, { path }] of graph.sheets.entries()) {
    const edits = changes.get(book.sheets[i].id);
    if (!edits) continue;
    let text = false,
      shared = false;
    for (const value of edits.values())
      if (typeof value === "string") {
        text = true;
        break;
      }
    if (!text) continue;
    changeXml(parts.get(path)!, {
      open({ path, tag }) {
        if (
          path === "worksheet/sheetData/row/c" &&
          tag.attributes.t?.value === "s" &&
          typeof edits.get(tag.attributes.r?.value) === "string"
        )
          shared = true;
      },
    });
    if (shared) return true;
  }
  return false;
}

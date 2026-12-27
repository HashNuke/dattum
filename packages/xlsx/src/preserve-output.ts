import { storedCells, type Workbook } from "@dattum/core";
import { zipSync } from "fflate";
import { inputLimit, unpack } from "./archive.js";
import { decodeParts } from "./import.js";
import { InputIssue } from "./input-issue.js";
import { expandedBookLimit } from "./limit.js";
import { preserveBook } from "./preserve-book.js";
import { preservedChanges, type ValueChanges } from "./preserve-changes.js";
import { styleCount } from "./preserve-indexes.js";
import { stringTable } from "./preserve-strings.js";
import { changesSharedText, sharedUsage } from "./shared-usage.js";
import { preservationGraph } from "./preserve-package.js";
import { preserveSheet } from "./preserve-sheet.js";
import { PreservationIssue, requireProfile } from "./preserve-xml.js";
import type { XlsxTextIssue } from "./preserve.js";
import type { Parts } from "./xml.js";

function rewrite(
  parts: Parts,
  opened: ReturnType<typeof decodeParts>,
  changes: ValueChanges,
) {
  const graph = preservationGraph(parts, opened);
  // Recovery is acceptable for viewing. A reviewed copy must retain one
  // consistent source window, regardless of the live presenter selection.
  requireProfile(!opened.document.openingIssue, "workbook");
  const { styles, strings, book, sheets, profile } = graph;
  // Charge untouched parts first, then each sheet and workbook in output
  // order. A later sheet cannot reclaim bytes of an already retained part.
  const editable = new Set([book, ...sheets.map((sheet) => sheet.path)]);
  if (strings) editable.add(strings);
  const budget = { remaining: expandedBookLimit };
  for (const [path, bytes] of parts)
    if (!editable.has(path)) budget.remaining -= bytes.length;
  const stylesCount = styles ? styleCount(parts.get(styles)!, profile) : 0;
  const usage =
    strings &&
    changesSharedText(parts, opened.document.workbook, graph, changes)
      ? sharedUsage(
          parts,
          opened.document.workbook,
          graph,
          stylesCount,
          changes,
        )
      : undefined;
  const table = strings
    ? stringTable(
        parts.get(strings)!,
        profile,
        usage?.changed ? usage : undefined,
        budget,
      )
    : undefined;
  const indexes = {
    budget,
    styles: stylesCount,
    strings: table?.count ?? 0,
    positions: table?.positions,
  };
  const expected = new Map(parts);
  let removedCaches = 0,
    reindexedCells = 0,
    changedCells = 0,
    changedParts = 0,
    hasView = false,
    recalculation = false,
    documentIds = false;
  function replace(path: string, bytes: Uint8Array) {
    if (bytes === parts.get(path)) return;
    expected.set(path, bytes);
    changedParts++;
  }
  if (table && strings) replace(strings, table.bytes);
  for (const [index, { path }] of sheets.entries()) {
    const source = opened.document.workbook.sheets[index];
    const edits = changes.get(source.id);
    const sheet = preserveSheet(
      indexes,
      parts.get(path)!,
      profile,
      source,
      edits,
    );
    replace(path, sheet.bytes);
    hasView ||= sheet.hasView;
    changedCells += edits?.size ?? 0;
    reindexedCells += sheet.reindexed;
    removedCaches += sheet.caches;
    recalculation ||= sheet.formulas > 0;
    documentIds ||= sheet.identifiers;
  }
  const main = preserveBook(parts.get(book)!, profile, recalculation, budget);
  requireProfile(
    (!hasView || main.views === 1) &&
      main.sheets.length === sheets.length &&
      sheets.every(({ id }, index) => id === main.sheets[index]),
    "workbook",
  );
  requireProfile(!opened.document.blocked.length, "package");
  replace(book, main.bytes);
  const files: Record<string, Uint8Array> = Object.create(null);
  let total = 0;
  for (const [path, bytes] of expected) {
    total += bytes.length;
    if (total > expandedBookLimit)
      throw new InputIssue("limit", "Edited workbook exceeds expansion limits");
    files[path] = bytes;
  }
  // No ZIP-level metadata is preserved. Use one fixed local timestamp for
  // both headers and give repeated jobs on identical inputs the same output.
  const bytes = zipSync(files, { level: 3, mtime: new Date(2000, 0, 1) });
  if (bytes.length > inputLimit)
    throw new InputIssue("limit", "Edited workbook exceeds 32 MiB");
  return {
    expected,
    bytes,
    shared:
      table?.positions && usage
        ? {
            ordinals: usage.ordinals,
            positions: table.positions,
            styles: stylesCount,
            counted: table.counted,
          }
        : undefined,
    summary: {
      ...(table?.positions && usage && strings
        ? {
            sharedStrings: {
              references: usage.references,
              originalEntries: table.count,
              entries: table.positions.size,
              reindexedCells,
              tableChanged: table.bytes !== parts.get(strings),
            },
          }
        : {}),
      dialect: profile.dialect,
      changedCells,
      editedSheets: changes.size,
      changedParts,
      retainedParts: parts.size - changedParts,
      removedCaches,
      recalculation,
      sourceLocation: main.location,
      documentIds: documentIds || main.identifiers,
    },
  };
}

/** Compare every uncompressed entry independent of the workbook importer.
 * Re-reading alone cannot notice dropped metadata or altered XML spelling. */
async function verify(
  bytes: Uint8Array<ArrayBuffer>,
  expected: Parts,
  current: Workbook,
  shared: ReturnType<typeof rewrite>["shared"],
  source: ReturnType<typeof decodeParts>,
) {
  const check = await unpack(bytes);
  requireProfile(check.size === expected.size, "verification");
  for (const [path, source] of expected) {
    const value = check.get(path);
    requireProfile(value?.length === source.length, "verification");
    for (let i = 0; i < source.length; i++)
      if (value[i] !== source[i]) throw new PreservationIssue("verification");
  }
  const reopened = decodeParts(check);
  const { document } = reopened;
  if (shared) {
    // Logical equality alone cannot detect an orphan or a change between
    // inline and shared storage. Check the physical uses after unpacking.
    const graph = preservationGraph(check, reopened);
    const used = sharedUsage(check, document.workbook, graph, shared.styles);
    requireProfile(
      graph.strings &&
        used.references === shared.ordinals.length &&
        used.ordinals.every((ordinal, i) => ordinal === shared.ordinals[i]) &&
        used.source.size === shared.positions.size,
      "verification",
    );
    for (const [index, value] of used.source)
      requireProfile(shared.positions.get(value) === index, "verification");
    const checked = stringTable(check.get(graph.strings)!, graph.profile, used);
    requireProfile(checked.counted === shared.counted, "verification");
  }
  requireProfile(
    !document.blocked.length &&
      !document.openingIssue &&
      document.activeSheetId === source.document.activeSheetId &&
      reopened.view.verificationKey() === source.view.verificationKey() &&
      preservedChanges(document.workbook, current)?.size === 0,
    "verification",
  );
  // The diff intentionally ignores caches in the editor snapshot. Verify the
  // actual file independently so an old result can never be offered as fresh.
  for (const sheet of document.workbook.sheets)
    for (const { value } of storedCells(sheet)) {
      if (typeof value === "object" && "formula" in value)
        requireProfile(value.cached === undefined, "verification");
    }
}

/** Reopen the original on every call. Nothing the caller reports about
 * eligibility, omitted features or individual edits grants permission. */
export async function preservedXlsx(
  bytes: Uint8Array<ArrayBuffer>,
  current: Workbook,
) {
  const start = performance.now();
  const parts = await unpack(bytes),
    opened = decodeParts(parts);
  const decoded = performance.now();
  let changes: ValueChanges | undefined;
  let textIssue: XlsxTextIssue | undefined;
  try {
    changes = preservedChanges(opened.document.workbook, current, (issue) => {
      textIssue = issue;
    });
  } catch (error) {
    if (error instanceof InputIssue) throw error;
    // Structurally typed callers can pass an invalid sparse container.
    changes = undefined;
  }
  if (!changes)
    return {
      status: "refused",
      reason: "edit",
      ...(textIssue ? { textIssue } : {}),
    } as const;
  if (!changes.size) return { status: "unchanged" } as const;
  const compared = performance.now();
  try {
    const candidate = rewrite(parts, opened, changes);
    const rewritten = performance.now();
    try {
      await verify(
        candidate.bytes,
        candidate.expected,
        current,
        candidate.shared,
        opened,
      );
    } catch (error) {
      if (error instanceof InputIssue && error.code === "limit") throw error;
      throw new PreservationIssue("verification");
    }
    return {
      status: "ready",
      ...candidate.summary,
      bytes: candidate.bytes.buffer,
      decodeMs: decoded - start,
      compareMs: compared - decoded,
      rewriteMs: rewritten - compared,
      verifyMs: performance.now() - rewritten,
    } as const;
  } catch (error) {
    if (error instanceof PreservationIssue)
      return { status: "refused", reason: error.reason } as const;
    throw error;
  }
}

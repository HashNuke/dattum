import { insertLayout, type Layout } from "./layout.js";
import { insertFormats, type Formats } from "./styles.js";
import { parseFormula, type ReferencePoint } from "@dattum/formulas";
import { resolve, transformReference } from "@dattum/formulas/operations";
import type { FormulaCell } from "@dattum/formulas";
import {
  sheetById,
  readStoredCell,
  storedCells,
  type Workbook,
  type StoredValue,
} from "./workbook.js";
import type { CellChange } from "./transactions.js";

/** Insert rows or columns before a zero-based source position in a single transaction.
 * Omitting count inserts one. The insertion and every shifted coordinate must fit the
 * sheet. Moving or rewriting a formula with an imported result rejects the batch. */
export type Insertion = Readonly<{
  kind: "insert";
  sheetId: string;
  axis: "row" | "column";
  before: number;
  /** Positive integer number of new rows or columns. Defaults to one. */
  count?: number;
  revision: number;
}>;
/** Rewrite only the selected static single-cell occurrences at this revision. */
export type Retarget = Readonly<{
  kind: "retarget";
  from: FormulaCell;
  to: FormulaCell;
  ids: readonly string[];
  revision: number;
}>;
/** Host protection for structural edits. A permitted owner grants access to the whole formula.
 * Use a trusted reviewer who may inspect all affected coordinates and their source.
 */
export type ReferencePolicy = Readonly<{
  /** Refuse changes if external metadata cannot be adjusted safely. */
  unsupportedMetadata?: boolean;
  /** Increment on permission changes. */
  version: () => number;
  /** Authorize source reads, moved cells and formula writes. */
  allow: (cell: FormulaCell, action: "read" | "write") => boolean;
}>;
/** An exact before and after formula diff, including owner movement. */
export type FormulaDiff = Readonly<{
  from: FormulaCell;
  to: FormulaCell;
  before: string;
  after: string;
}>;
/** Review handle scoped to one workbook. Excluded counts unselected direct overlaps. */
export type ReferencePreview = Readonly<{
  token: symbol;
  revision: number;
  moved: number;
  formulas: readonly FormulaDiff[];
  excluded: number;
}>;
/** Atomic, revision-bound structural and occurrence edits. */
export interface ReferenceActions {
  /** Validate against the current snapshot and return a non-mutating proposal. */
  previewReferences(
    request: Insertion | Retarget,
    policy?: ReferencePolicy,
  ): ReferencePreview;
  /** Revalidate and publish once. Stale previews throw without writing. */
  commitReferences(token: symbol): number;
  /** Release a pending plan. */
  cancelReferences(token: symbol): void;
}
export const structuralWriteLimit = 500000;
type Request = Required<Insertion> | Retarget;
export type Write = FormulaCell & { value: StoredValue | undefined };
function id(c: FormulaCell) {
  return JSON.stringify([c.sheetId, c.row, c.column]);
}
// A retained policy coordinate must never include a write's stored value.
export function coordinate({ sheetId, row, column }: FormulaCell) {
  return Object.freeze({ sheetId, row, column });
}
function point(book: Workbook, at: FormulaCell) {
  const pos = coordinate(at);
  const sheet = sheetById(book, pos.sheetId);
  if (!sheet) throw Error("Unknown sheet");
  readStoredCell(sheet, pos);
  return pos;
}
export function permit(
  policy: ReferencePolicy | undefined,
  at: FormulaCell,
  action: "read" | "write",
) {
  if (policy === undefined) return;
  const allowed = policy.allow(coordinate(at), action);
  if (allowed !== true) {
    void Promise.resolve(allowed).catch(() => undefined);
    throw Error("Protected reference");
  }
}
export function scope(p?: ReferencePolicy) {
  if (p === undefined) return 0;
  if (!p || typeof p.allow !== "function" || p.unsupportedMetadata)
    throw Error("Unsupported reference policy or metadata");
  const n = p.version();
  if (!Number.isSafeInteger(n) || n < 0) {
    void Promise.resolve(n).catch(() => undefined);
    throw Error("Invalid policy version");
  }
  return n;
}
function capture(book: Workbook, input: Insertion | Retarget) {
  const { revision, kind } = input;
  if (book.revision !== revision) throw Error("Stale revision");
  if (kind === "insert") {
    const { axis, before, sheetId, count = 1 } = input;
    if (
      !sheetById(book, sheetId) ||
      !["row", "column"].includes(axis) ||
      !Number.isInteger(before) ||
      !Number.isInteger(count) ||
      before < 0 ||
      count < 1 ||
      before + count > (axis === "row" ? 1048576 : 16384)
    )
      throw RangeError("Invalid insertion");
    return { kind, axis, before, count, sheetId, revision } as const;
  }
  if (kind !== "retarget") throw Error("Unsupported transformation");
  const { ids } = input;
  if (!Array.isArray(ids) || !ids.length || ids.length > 10000)
    throw Error("Invalid occurrences");
  const list = Array.from({ length: ids.length }, (_, i) => ids[i]);
  if (
    list.some((x) => typeof x !== "string") ||
    new Set(list).size !== list.length
  )
    throw Error("Invalid occurrences");
  return {
    kind,
    revision,
    from: point(book, input.from),
    to: point(book, input.to),
    ids: list,
  } as const;
}
// One coordinate can be both a vacated source and a destination. A
// destination always wins. Bound unique positions during the scan, before
// allocating the validation batch or processing another formula.
export function structuralWrite(
  changes: Map<string, Write>,
  at: FormulaCell,
  value?: StoredValue,
) {
  const key = id(at);
  if (value !== undefined || !changes.has(key))
    changes.set(key, { ...at, value });
  if (changes.size > structuralWriteLimit)
    throw RangeError("At most " + structuralWriteLimit + " writes");
}

function transform(book: Workbook, request: Request, policy?: ReferencePolicy) {
  const inserting = request.kind === "insert";
  if (inserting && book.conditions?.some((r) => r.sheetId === request.sheetId))
    throw Error("Remove conditional rules before insertion");
  if (inserting && book.tables?.some((t) => t.sheetId === request.sheetId))
    throw Error("Cannot insert on a table sheet");
  const changes = new Map<string, Write>();
  const formulas: FormulaDiff[] = [];
  const selected = new Set(!inserting ? request.ids : []);
  let moved = 0,
    excluded = 0;
  if (!inserting) {
    if (id(request.from) === id(request.to))
      throw Error("Choose a different destination");
    // Check the requested owners before looking for matching source tokens.
    for (const entry of selected) {
      const offset = entry.lastIndexOf("@");
      const [sheetId, row, column] = JSON.parse(entry.slice(0, offset));
      const owner = point(book, { sheetId, row, column });
      permit(policy, owner, "read");
      permit(policy, owner, "write");
    }
    permit(policy, request.from, "read");
    permit(policy, request.to, "read");
  }
  for (const sheet of book.sheets)
    for (const { row, column, value } of storedCells(sheet)) {
      const from = { sheetId: sheet.id, row, column },
        to = { ...from };
      let replacement = value;
      const moving =
        inserting &&
        request.sheetId === sheet.id &&
        from[request.axis] >= request.before;
      if (moving) {
        to[request.axis] += request.count;
        readStoredCell(sheet, to);
        structuralWrite(changes, from);
        moved++;
      }
      if (typeof value === "object" && "formula" in value) {
        const parsed = parseFormula(value.formula);
        if (parsed.problem && inserting)
          throw Error("Unsupported formula blocks insertion");
        let after = parsed.source;
        for (const ref of parsed.references.slice().reverse()) {
          const area = resolve(book, sheet.id, ref);
          if (!area && inserting)
            throw Error("Unresolved reference blocks insertion");
          if (!area) continue;
          let next: string;
          if (inserting) {
            if (area.sheetId !== request.sheetId) continue;
            const { axis, before, count } = request;
            function shift(p: ReferencePoint) {
              const n = p[axis];
              return n !== undefined && n >= before
                ? { ...p, [axis]: n + count }
                : p;
            }
            // Leave untouched spans verbatim, including their original case.
            if (
              Math.max(ref.first[axis] ?? -1, ref.last?.[axis] ?? -1) < before
            )
              continue;
            next = transformReference(parsed.source, ref, shift);
          } else {
            const { from: source, to: destination } = request;
            if (
              area.sheetId !== source.sheetId ||
              source.row < area.top ||
              source.row > area.bottom ||
              source.column < area.left ||
              source.column > area.right
            )
              continue;
            if (ref.last || !selected.delete(id(from) + "@" + ref.start)) {
              try {
                permit(policy, from, "read");
                excluded++;
              } catch {
                // Omit inaccessible overlaps from the count.
              }
              continue;
            }
            if (parsed.problem) throw Error("Unsupported formula");
            next = transformReference(parsed.source, ref, (p) => ({
              ...p,
              row: destination.row,
              column: destination.column,
            }));
            if (source.sheetId !== destination.sheetId) {
              const target = sheetById(book, destination.sheetId)!;
              next =
                "'" +
                target.name.replaceAll("'", "''") +
                "'!" +
                next.slice(next.lastIndexOf("!") + 1);
            }
          }
          after = after.slice(0, ref.start) + next + after.slice(ref.end);
        }
        if (after !== parsed.source) {
          if (parseFormula(after).problem)
            throw Error("Unsupported transformed formula");
          replacement = Object.freeze({ formula: after });
        }
        if (moving || replacement !== value) {
          if (inserting && value.cached !== undefined)
            throw Error("Cannot move or rewrite a cached formula");
          formulas.push(
            Object.freeze({
              from: Object.freeze(from),
              to: Object.freeze(to),
              before: parsed.source,
              after,
            }),
          );
        }
      }
      if (moving || replacement !== value) {
        permit(policy, from, "read");
        permit(policy, from, "write");
        permit(policy, to, "write");
        structuralWrite(changes, to, replacement);
      }
    }
  if (selected.size) throw Error("Stale or non-static occurrence");
  return {
    writes: [...changes.values()],
    formulas: Object.freeze(formulas),
    moved,
    excluded,
  };
}
export function referenceActions(
  current: () => Workbook,
  guard: () => void,
  protect: <T>(fn: () => T) => T,
  validate: (
    revision: number,
    writes: Write[],
    formats?: Formats,
    layout?: Layout,
  ) => readonly CellChange[],
  publish: (
    changes: readonly CellChange[],
    insertion: boolean,
    coordinates: number,
    check: () => void,
  ) => number,
): ReferenceActions {
  // A single outstanding review avoids retaining multiple full-sheet insertion plans.
  let active: { token: symbol; commit: () => number } | undefined;
  // Keep the caller's object outside the lexical scope retained by review
  // and history callbacks. It may also own a large view or source file.
  function snapshotRequest(input: Insertion | Retarget) {
    return protect(() => capture(current(), input));
  }
  return {
    previewReferences(input, policy) {
      const request = snapshotRequest(input);
      const version = protect(() => scope(policy));
      function check() {
        if (protect(() => scope(policy)) !== version)
          throw Error("Policy changed");
      }
      function plan() {
        const result = protect(() => transform(current(), request, policy));
        let formats, layout;
        if (request.kind === "insert") {
          formats = insertFormats(current(), request, !!policy);
          layout = insertLayout(current(), request, !!policy);
        }
        const changes = validate(
          request.revision,
          result.writes,
          formats,
          layout,
        );
        check();
        return { ...result, changes };
      }
      const { formulas, moved, excluded } = plan();
      const token = Symbol();
      // Retain only the captured request. Never hold the full move batch while
      // the host reviews a diff, and rerun authorization at commit time.
      active = {
        token,
        commit() {
          if (request.revision !== current().revision)
            throw Error("Stale revision");
          check();
          const { changes, writes } = plan();
          const affected = policy ? writes.map(coordinate) : [];
          active = undefined;
          return publish(
            changes,
            request.kind === "insert",
            affected.length,
            () => {
              if (policy === undefined) return;
              const before = scope(policy);
              if (request.kind === "retarget") {
                permit(policy, request.from, "read");
                permit(policy, request.to, "read");
              }
              for (const c of affected) {
                permit(policy, c, "read");
                permit(policy, c, "write");
              }
              if (scope(policy) !== before) throw Error("Policy changed");
            },
          );
        },
      };
      return Object.freeze({
        token,
        revision: request.revision,
        formulas,
        moved,
        excluded,
      });
    },
    commitReferences(token) {
      guard();
      if (!active || active.token !== token)
        throw Error("Expired reference preview");
      return active.commit();
    },
    cancelReferences(token) {
      guard();
      if (active?.token === token) active = undefined;
    },
  };
}

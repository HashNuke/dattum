import { insertLayout, type Layout } from "./layout.js";
import { insertFormats, type Formats } from "./styles.js";
import { parseFormula, type ReferencePoint } from "./expression.js";
import { resolve, transformReference, type FormulaCell } from "./references.js";
import {
  readStoredCell,
  storedCells,
  type Workbook,
  type StoredValue,
} from "./workbook.js";
import type { CellChange } from "./transactions.js";

/** Insert one row or column before a zero-based source position. */
export type Insertion = Readonly<{
  kind: "insert";
  sheetId: string;
  axis: "row" | "column";
  before: number;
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
type Write = FormulaCell & { value: StoredValue | undefined };
function id(c: FormulaCell) {
  return JSON.stringify([c.sheetId, c.row, c.column]);
}
function permit(
  policy: ReferencePolicy | undefined,
  at: FormulaCell,
  action: "read" | "write",
) {
  if (policy === undefined) return;
  const allowed = policy.allow(
    Object.freeze({ sheetId: at.sheetId, row: at.row, column: at.column }),
    action,
  );
  if (allowed !== true) {
    void Promise.resolve(allowed).catch(() => undefined);
    throw Error("Protected reference");
  }
}
function scope(p?: ReferencePolicy) {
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
    const { axis, before, sheetId } = input;
    if (
      !book.sheets.some((s) => s.id === sheetId) ||
      !["row", "column"].includes(axis) ||
      !Number.isInteger(before) ||
      before < 0 ||
      before >= (axis === "row" ? 1048576 : 16384)
    )
      throw RangeError("Invalid insertion");
    return { kind, axis, before, sheetId, revision } as const;
  }
  if (kind !== "retarget") throw Error("Unsupported transformation");
  const point = ({ row, column, sheetId }: FormulaCell) => {
    const sheet = book.sheets.find((s) => s.id === sheetId);
    if (!sheet) throw Error("Unknown sheet");
    readStoredCell(sheet, { row, column });
    return { row, column, sheetId };
  };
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
    from: point(input.from),
    to: point(input.to),
    ids: list,
  } as const;
}
function transform(
  book: Workbook,
  request: Insertion | Retarget,
  policy?: ReferencePolicy,
) {
  if (
    request.kind === "insert" &&
    book.conditions?.some((r) => r.sheetId === request.sheetId)
  )
    throw Error("Remove conditional rules before insertion");
  if (
    request.kind === "insert" &&
    book.tables?.some((t) => t.sheetId === request.sheetId)
  )
    throw Error("Cannot insert on a table sheet");
  const changes = new Map<string, Write>(),
    cleared = new Map<string, Write>();
  const formulas: FormulaDiff[] = [];
  const selected = new Set(request.kind === "retarget" ? request.ids : []);
  let moved = 0,
    excluded = 0;
  if (request.kind === "retarget") {
    if (id(request.from) === id(request.to))
      throw Error("Choose a different destination");
    // Check the requested owners before looking for matching source tokens.
    for (const entry of selected) {
      const offset = entry.lastIndexOf("@");
      const [sheetId, row, column] = JSON.parse(entry.slice(0, offset));
      const sheet = book.sheets.find((s) => s.id === sheetId);
      if (!sheet) throw Error("Invalid occurrence");
      const owner = { sheetId, row, column };
      readStoredCell(sheet, owner);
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
        request.kind === "insert" &&
        request.sheetId === sheet.id &&
        from[request.axis] >= request.before;
      if (request.kind === "insert" && moving) {
        to[request.axis]++;
        readStoredCell(sheet, to);
        cleared.set(id(from), { ...from, value: undefined });
        moved++;
      }
      if (typeof value === "object" && "formula" in value) {
        const parsed = parseFormula(value.formula);
        if (parsed.problem && request.kind === "insert")
          throw Error("Unsupported formula blocks insertion");
        let after = parsed.source;
        for (const ref of parsed.references.slice().reverse()) {
          const area = resolve(book, sheet.id, ref);
          if (!area && request.kind === "insert")
            throw Error("Unresolved reference blocks insertion");
          if (!area) continue;
          let next: string;
          if (request.kind === "insert") {
            if (area.sheetId !== request.sheetId) continue;
            const { axis, before } = request;
            function shift(p: ReferencePoint) {
              const n = p[axis];
              return n !== undefined && n >= before
                ? { ...p, [axis]: n + 1 }
                : p;
            }
            const endpoints = [ref.first, ref.last].filter(
              (p) => p !== undefined,
            );
            if (!endpoints.some((p) => shift(p) !== p)) continue;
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
              const target = book.sheets.find(
                (s) => s.id === destination.sheetId,
              )!;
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
        if (moving || replacement !== value)
          formulas.push(
            Object.freeze({
              from: Object.freeze(from),
              to: Object.freeze(to),
              before: parsed.source,
              after,
            }),
          );
      }
      if (moving || replacement !== value) {
        permit(policy, from, "read");
        permit(policy, from, "write");
        permit(policy, to, "write");
        changes.set(id(to), { ...to, value: replacement });
      }
    }
  if (selected.size) throw Error("Stale or non-static occurrence");
  for (const [key, clear] of cleared)
    if (!changes.has(key)) changes.set(key, clear);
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
  let active:
    | {
        token: symbol;
        request: Insertion | Retarget;
        policy?: ReferencePolicy;
        version: number;
      }
    | undefined;
  function plan(
    request: Insertion | Retarget,
    policy: ReferencePolicy | undefined,
    version: number,
  ) {
    const result = protect(() => transform(current(), request, policy));
    const formats =
      request.kind === "insert"
        ? insertFormats(current(), request, !!policy)
        : undefined;
    const layout =
      request.kind === "insert"
        ? insertLayout(current(), request, !!policy)
        : undefined;
    const changes = validate(request.revision, result.writes, formats, layout);
    if (protect(() => scope(policy)) !== version) throw Error("Policy changed");
    return { ...result, changes };
  }
  return {
    previewReferences(input, policy) {
      guard();
      const request = protect(() => capture(current(), input)),
        version = protect(() => scope(policy));
      const { formulas, moved, excluded } = plan(request, policy, version);
      const token = Symbol();
      active = { token, request, policy, version };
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
      const { request, version, policy } = active;
      if (request.revision !== current().revision)
        throw Error("Stale revision");
      if (protect(() => scope(policy)) !== version)
        throw Error("Policy changed");
      const { changes, writes } = plan(request, policy, version);
      const affected = policy
        ? writes.map(({ row, column, sheetId }) => ({ row, column, sheetId }))
        : [];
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
    cancelReferences(token) {
      guard();
      if (active?.token === token) active = undefined;
    },
  };
}

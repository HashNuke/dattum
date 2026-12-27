import {
  parseFormula,
  dynamicCalls,
  type ParsedFormula,
} from "./expression.js";
import { resolve, type Area, type FormulaCell } from "./references.js";
import { spatial } from "./spatial.js";
import type { FormulaSnapshot } from "./source.js";

export type Owner = { at: FormulaCell; parsed: ParsedFormula; runtime: Area[] };
/** A compact inclusive rectangle. Permission callbacks must authorize every cell of the rectangle. */
export type DependencyArea = Readonly<Area>;
/** A trusted synchronous policy. An allowed owner grants access to that formula's reference text. */
export type DependencyAccess = Readonly<{
  /** Increment when permissions change. */
  version: () => number;
  /** Authorize the complete area, including references in a permitted formula. */
  allow: (area: DependencyArea) => boolean;
}>;
/** Query a fixed A1 cell or rectangle at the exact current revision. */
export type DependencyQuery = Readonly<{
  sheetId: string;
  area: string;
  revision: number;
  match?: "exact" | "contained" | "intersects";
  downstream?: boolean;
  limit: number;
  cursor?: symbol;
}>;
/** A direct occurrence or downstream witness. Runtime observations have no editable text. */
export type DependencyMatch = Readonly<{
  id: string;
  owner: FormulaCell;
  area: DependencyArea;
  kind: "static" | "runtime";
  token?: string;
  start?: number;
  end?: number;
  path: readonly FormulaCell[];
}>;
/** Incomplete means the static and observed edges cannot prove absence. */
export type DependencyPage = Readonly<{
  revision: number;
  matches: readonly DependencyMatch[];
  incomplete: boolean;
  cycle: boolean;
  truncated: boolean;
  cursor?: symbol;
}>;
/** Fixed-address first-page changes after a commit. */
export type DependencyUpdate = Readonly<{
  page: DependencyPage;
  added: readonly DependencyMatch[];
  removed: readonly DependencyMatch[];
}>;
type Entry = Omit<DependencyMatch, "path">;
/** Represent a cell as an inclusive dependency rectangle. */
export function cellArea(c: FormulaCell): Area {
  return {
    sheetId: c.sheetId,
    top: c.row,
    bottom: c.row,
    left: c.column,
    right: c.column,
  };
}
function test(access: DependencyAccess | undefined, area: Area) {
  if (access === undefined) return true;
  const allowed = access.allow(Object.freeze({ ...area }));
  if (typeof allowed !== "boolean") {
    void Promise.resolve(allowed).catch(() => undefined);
    throw Error("Invalid access decision");
  }
  return allowed;
}
function contains(a: Area, b: Area) {
  return (
    a.sheetId === b.sheetId &&
    a.top <= b.top &&
    a.left <= b.left &&
    a.bottom >= b.bottom &&
    a.right >= b.right
  );
}
function identity(c: FormulaCell) {
  return JSON.stringify([c.sheetId, c.row, c.column]);
}
function entries(book: FormulaSnapshot, owner: Owner) {
  const list: Entry[] = [];
  const { parsed, runtime } = owner,
    at = Object.freeze({ ...owner.at });
  const id = identity(at);
  for (const ref of parsed.references) {
    const area = resolve(book, at.sheetId, ref);
    if (!area) continue;
    list.push({
      id: id + "@" + ref.start,
      owner: at,
      area: Object.freeze(area),
      kind: "static",
      token: parsed.source.slice(ref.start, ref.end),
      start: ref.start,
      end: ref.end,
    });
  }
  runtime.forEach((area, i) =>
    list.push({
      id: id + "~" + i,
      owner: at,
      area: Object.freeze({ ...area }),
      kind: "runtime",
    }),
  );
  return list;
}
function unresolved(owner: Owner, count: number) {
  const { parsed, runtime } = owner;
  if (parsed.problem || count < parsed.references.length + runtime.length)
    return true;
  return dynamicCalls(parsed) > runtime.length;
}
function build(book: FormulaSnapshot, owners: Map<string, Owner>) {
  const items: Entry[] = [];
  let incomplete = !!book.externalDependencies;
  for (const owner of owners.values()) {
    const list = entries(book, owner);
    items.push(...list);
    if (unresolved(owner, list.length)) incomplete = true;
  }
  // Editing an owner moves it to the end of the map. A tied reference
  // must still use the same path as a fresh scan, or a watcher can report
  // a removed dependency and a new one when only a literal changed.
  const order = new Map(book.sheets.map((sheet, i) => [sheet.id, i]));
  const find = spatial(
    items,
    ({ owner: a }, { owner: b }) =>
      order.get(a.sheetId)! - order.get(b.sheetId)! ||
      a.row - b.row ||
      a.column - b.column,
  );
  return { find, incomplete };
}
type Index = ReturnType<typeof build>;
type Progress = { cycle: boolean; incomplete: boolean };
function* traverse(
  index: Index,
  area: Area,
  query: DependencyQuery,
  access: DependencyAccess | undefined,
  status: Progress,
): Generator<DependencyMatch> {
  const pending: { area: Area; path: FormulaCell[] }[] = [{ area, path: [] }];
  const visited = new Set<string>();
  // Keep the traversed graph as well as a single witness path per owner.
  // Two owners reached as siblings may still form a cycle through each other.
  const edges = new Map<string, string[]>(),
    incoming = new Map<string, number>();
  let remaining = 500000;
  for (const current of pending) {
    const direct = !current.path.length;
    for (const item of index.find(current.area)) {
      if (--remaining < 0) {
        status.incomplete = true;
        return;
      }
      if (
        direct &&
        query.match &&
        query.match !== "intersects" &&
        (!contains(area, item.area) ||
          (query.match === "exact" && !contains(item.area, area)))
      )
        continue;
      if (!test(access, cellArea(item.owner)) || !test(access, item.area))
        continue;
      const id = identity(item.owner);
      if (!direct) {
        const parent = identity(current.path.at(-1)!);
        const children = edges.get(parent) ?? [];
        children.push(id);
        edges.set(parent, children);
        incoming.set(id, (incoming.get(id) ?? 0) + 1);
      }
      if (!direct && visited.has(id)) continue;
      const path = [...current.path, item.owner];
      if (query.downstream && !visited.has(id)) {
        visited.add(id);
        if (path.length >= 64 || visited.size > 100000)
          status.incomplete = true;
        else pending.push({ area: cellArea(item.owner), path });
      }
      yield Object.freeze({ ...item, path: Object.freeze(path) });
    }
  }
  if (query.downstream) {
    const ready = [...visited].filter((id) => !incoming.get(id));
    for (const id of ready)
      for (const child of edges.get(id) ?? []) {
        const n = incoming.get(child)! - 1;
        incoming.set(child, n);
        if (!n) ready.push(child);
      }
    status.cycle = ready.length !== visited.size;
  }
}
type Watch = Omit<DependencyQuery, "cursor" | "revision">;
export function dependencyTools(
  owners: Map<string, Owner>,
  snapshot: () => FormulaSnapshot,
  watch: (listener: (active: () => boolean) => void) => () => void,
  access?: DependencyAccess,
) {
  if (
    access !== undefined &&
    (!access ||
      typeof access.allow !== "function" ||
      typeof access.version !== "function")
  )
    throw TypeError("Invalid dependency policy");
  type Session = {
    signature: string;
    iterator: Generator<DependencyMatch>;
    status: Progress;
    next?: DependencyMatch;
  };
  // An inspector can outlive the source. Scope its index and unfinished
  // cursors to a weak snapshot key so disposal releases the document.
  const indexes = new WeakMap<
    FormulaSnapshot,
    { index: Index; cursors: Map<symbol, Session> }
  >();
  function version() {
    if (access === undefined) return 0;
    const v = access.version();
    if (!Number.isSafeInteger(v) || v < 0) {
      void Promise.resolve(v).catch(() => undefined);
      throw Error("Invalid policy version");
    }
    return v;
  }
  function dependents(query: DependencyQuery): DependencyPage {
    const book = snapshot(),
      scope = version();
    const { sheetId, revision, area, limit, match, downstream, cursor } = query;
    if (revision !== book.revision) throw Error("Stale revision");
    if (
      !Number.isInteger(limit) ||
      limit < 1 ||
      limit > 1000 ||
      (downstream !== undefined && typeof downstream !== "boolean") ||
      typeof area !== "string" ||
      !book.sheets.some((s) => s.id === sheetId) ||
      !["exact", "contained", "intersects", undefined].includes(match)
    )
      throw Error("Invalid dependency query");
    const ref = parseFormula(area).tree;
    if (ref?.kind !== "reference" || ref.sheet !== undefined)
      throw Error("Expected unqualified area");
    const region = resolve(book, sheetId, ref)!;
    if (!test(access, region)) throw Error("Access denied");
    const signature = JSON.stringify([
      scope,
      revision,
      area,
      sheetId,
      match,
      downstream,
      limit,
    ]);
    let cached = indexes.get(book);
    if (!cached) {
      cached = { index: build(book, owners), cursors: new Map() };
      indexes.set(book, cached);
    }
    const { index, cursors } = cached;
    let session: Session;
    if (cursor !== undefined) {
      const previous = cursors.get(cursor);
      if (previous?.signature !== signature) throw Error("Stale cursor");
      session = previous;
      cursors.delete(cursor);
    } else {
      const status = { cycle: false, incomplete: index.incomplete || !!access };
      session = {
        signature,
        iterator: traverse(
          index,
          region,
          { sheetId, revision, area, limit, match, downstream },
          access,
          status,
        ),
        status,
      };
    }
    const matches: DependencyMatch[] = [];
    while (matches.length < limit) {
      const m = session.next ?? session.iterator.next().value;
      session.next = undefined;
      if (!m) break;
      matches.push(m);
    }
    if (matches.length === limit) session.next = session.iterator.next().value;
    if (version() !== scope || snapshot() !== book)
      throw Error("Stale dependency query");
    const next = session.next ? Symbol() : undefined;
    if (next) {
      if (cursors.size >= 16) cursors.delete(cursors.keys().next().value!);
      cursors.set(next, session);
    }
    return Object.freeze({
      revision,
      matches: Object.freeze(matches),
      ...session.status,
      truncated: !!next,
      cursor: next,
    });
  }
  return {
    /** Page direct occurrences and optional downstream witnesses. A cursor can be consumed once. */
    dependents,
    /** List references owned by one visible formula, including observed runtime targets. */
    precedents(at: FormulaCell, revision: number): DependencyPage {
      const book = snapshot(),
        scope = version();
      const { sheetId, row, column } = at;
      const ownerCell = { sheetId, row, column };
      if (
        !Number.isInteger(row) ||
        row < 0 ||
        row >= 1048576 ||
        !Number.isInteger(column) ||
        column < 0 ||
        column >= 16384 ||
        !book.sheets.some((s) => s.id === sheetId) ||
        book.revision !== revision ||
        !test(access, cellArea(ownerCell))
      )
        throw Error("Access denied or stale revision");
      const owner = owners.get(identity(ownerCell));
      const all = owner ? entries(book, owner) : [];
      const matches = all
        .filter((m) => test(access, m.area))
        .map((m) => Object.freeze({ ...m, path: Object.freeze([m.owner]) }));
      if (scope !== version() || snapshot() !== book)
        throw Error("Stale dependency query");
      return {
        revision,
        matches,
        incomplete: !!access || (!!owner && unresolved(owner, all.length)),
        cycle: false,
        truncated: false,
      };
    },
    /** Follow a fixed address. Subscribe again when policy changes. */
    watchDependents(
      input: Watch,
      listener: (update: DependencyUpdate) => void,
    ) {
      const request = { ...input },
        scope = version();
      const read = () =>
        dependents({ ...request, revision: snapshot().revision });
      let previous = read();
      const key = (m: DependencyMatch) =>
        JSON.stringify([m.id, m.area, m.token, m.path]);
      return watch((active) => {
        if (previous.revision === snapshot().revision || version() !== scope)
          return;
        const page = read(),
          old = new Set(previous.matches.map(key)),
          current = new Set(page.matches.map(key));
        const update = {
          page,
          added: page.matches.filter((m) => !old.has(key(m))),
          removed: previous.matches.filter((m) => !current.has(key(m))),
        };
        // Authorization callbacks may cancel this watch while paging.
        if (!active()) return;
        previous = page;
        listener(update);
      });
    },
  };
}

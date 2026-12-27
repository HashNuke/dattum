import { address, columnName } from "./index.js";
import { cellArea } from "@dattum/formulas/operations";
import {
  type DependencyAccess,
  type DependencyArea,
  type DependencyMatch,
  type DependencyPage,
} from "@dattum/formulas";
import { parseFormula } from "@dattum/formulas";
import { formulaSession } from "./formula-session.js";
import { expandRange, mergeAt } from "./layout.js";
import { tableAt } from "./tables.js";
import type { ReferencePreview } from "./structural.js";
import {
  isVisible,
  parseAddress,
  readStoredCell,
  type Workbook,
} from "./workbook.js";
import type { WorkbookPresenter } from "./workbook-presenter.js";

type State = ReturnType<WorkbookPresenter["getSnapshot"]>;
/** Inspect the inputs of a formula or find the formulas affected by a selection. */
export type TraceDirection = "precedents" | "dependents";
/** A visible jump target. Use label and via for display. Hidden steps
 * have a generic label and no corresponding token in the view. As in the
 * workbook snapshot, raw dependency coordinates remain trusted host data. */
export type TraceMatch = DependencyMatch &
  Readonly<{
    label: string;
    via: readonly string[];
    editable: boolean;
  }>;
/** An immutable, single-use result for exactly one selection and revision. */
export type FormulaTracePage = Readonly<{
  direction: TraceDirection;
  label: string;
  revision: number;
  /** A page may contain no visible rows even when more is true. */
  matches: readonly TraceMatch[];
  /** Count omitted from this and previous pages because the target is
   * hidden. Absent for zero. A lower bound while more or incomplete is true.
   * Matches denied by the host policy are never counted. */
  hiddenMatches?: number;
  more: boolean;
  incomplete: boolean;
  /** Only a finished downstream traversal can rule out a cycle. */
  cycle?: boolean;
  message?: string;
}>;
/** Immutable before and after sources. Excluded counts other direct static overlaps. */
export type FormulaTraceReview = Pick<
  ReferencePreview,
  "formulas" | "excluded"
> &
  Readonly<{
    /** Revalidate the selected occurrences and publish one history entry. */
    apply: () => number;
    /** Abandon this review. A newer review stays active. */
    cancel: () => void;
  }>;
/** By default inspect 50 occurrences at a time. A policy always makes the trace read-only. */
export type FormulaTraceOptions = Readonly<{
  limit?: number;
  access?: DependencyAccess;
}>;

function name(book: Workbook, sheetId: string) {
  const name = book.sheets.find((s) => s.id === sheetId)!.name;
  return (
    (/^[A-Za-z_][A-Za-z0-9_]*$/.test(name)
      ? name
      : "'" + name.replaceAll("'", "''") + "'") + "!"
  );
}
function region({ top, left, bottom, right }: Omit<DependencyArea, "sheetId">) {
  if (top === 0 && bottom === 1048575)
    return columnName(left) + ":" + columnName(right);
  if (left === 0 && right === 16383) return top + 1 + ":" + (bottom + 1);
  const a = address({ row: top, column: left });
  return top === bottom && left === right
    ? a
    : a + ":" + address({ row: bottom, column: right });
}
function label(book: Workbook, area: DependencyArea) {
  return name(book, area.sheetId) + region(area);
}
function stored(state: State, at: State["selection"]) {
  const sheet = state.book.sheets.find((s) => s.id === state.sheetId)!;
  return readStoredCell(sheet, at);
}
function protectedCell(state: State, at: State["selection"]) {
  const v = stored(state, at);
  return (
    !!tableAt(state.book, state.sheetId, at) ||
    (typeof v === "object" && (!("formula" in v) || v.cached !== undefined))
  );
}
function direct(
  state: State,
  m: DependencyMatch,
  supported: Map<string, boolean>,
) {
  if (m.owner.sheetId !== state.sheetId) return false;
  const v = stored(state, m.owner);
  if (typeof v !== "object" || !("formula" in v)) return false;
  if (!supported.has(v.formula))
    supported.set(v.formula, !parseFormula(v.formula).problem);
  return (
    m.path.length === 1 &&
    supported.get(v.formula) === true &&
    m.kind === "static" &&
    /^\$?[a-z]{1,3}\$?[1-9]\d{0,6}$/i.test(m.token ?? "") &&
    !protectedCell(state, m.owner)
  );
}
type Request = {
  state: State;
  version: number;
  direction: TraceDirection;
  downstream: boolean;
  area: string;
  inputs?: DependencyPage;
  start: number;
  // Retain a completed visibility check only within this exact query.
  checked?: boolean;
  hiddenMatches?: number;
  cursor?: symbol;
};
const expired = "Formula trace expired. Read the current selection again.";

/**
 * Inspect a formula-enabled authored workbook using its live calculation.
 * A new read, selection, draft, history change or policy version expires the
 * previous page. Pass the original page and occurrence objects to actions.
 * Read again on presenter updates. Call dispose when the inspector closes.
 * The query can traverse hidden sheets to reach visible results. In workbooks
 * with hidden sheets, replacement requires a complete query without omissions.
 *
 * @example
 * const trace = createFormulaTrace(presenter);
 * const page = trace.read("dependents", true);
 * if (page.matches.length) trace.jump(page, page.matches[0]);
 * trace.dispose();
 */
export function createFormulaTrace(
  p: WorkbookPresenter,
  { limit = 50, access }: FormulaTraceOptions = {},
) {
  if (!Number.isInteger(limit) || limit < 1 || limit > 1000)
    throw RangeError("Choose a page size from 1 to 1000");
  const session = formulaSession(p, p.getSnapshot());
  const inspector = session.calculation.dependencies(access);
  const { editor } = session.entry;
  let pending: symbol | undefined;
  function cancelPreview() {
    // A different view can close us from its validator. Expire this review
    // immediately and release only our own editor token after validation.
    const token = pending;
    pending = undefined;
    if (token !== undefined)
      queueMicrotask(() => editor.cancelReferences(token));
  }
  let current: { page: FormulaTracePage; request: Request } | undefined;
  let disposed = false;
  let updates = 0;
  function invalidate() {
    cancelPreview();
    current = undefined;
    return ++updates;
  }
  let viewUpdates = 0;
  const stop = p.subscribe(() => {
    viewUpdates++;
    // A listener registered earlier may have just rendered the new page.
    if (current?.request.state !== p.getSnapshot()) invalidate();
  });
  function check(req: Request) {
    if (disposed) throw Error("Formula trace disposed");
    if (access && req.version !== access.version())
      throw Error("Policy changed");
    if (disposed) throw Error("Formula trace disposed");
    formulaSession(p, req.state);
  }
  function assertPage(page: FormulaTracePage) {
    const req = current?.request;
    if (!req || current?.page !== page) throw Error(expired);
    check(req);
    if (current?.page !== page) throw Error(expired);
    return req;
  }
  function load(req: Request, generation: number): FormulaTracePage {
    const { state, direction, downstream, area, inputs, start, cursor } = req;
    const { book, sheetId, revision, selection } = state;
    const result =
      inputs ??
      inspector.dependents({
        sheetId,
        area,
        revision,
        limit,
        cursor,
        downstream,
      });
    const rows = inputs
      ? inputs.matches.slice(start, start + limit)
      : result.matches;
    const more = inputs
      ? start + rows.length < inputs.matches.length
      : result.truncated;
    // Filter only after traversal. Removing hidden sheets from the graph
    // would disconnect visible formulas reached through hidden precedents.
    // Charge all rows to the same page limit, including omitted matches.
    const hidden = new Set(
      book.sheets.filter((s) => !isVisible(s)).map((s) => s.id),
    );
    const visible = rows.filter(
      (m) => !hidden.has((inputs ? m.area : m.owner).sheetId),
    );
    const hiddenMatches =
      (req.hiddenMatches ?? 0) + rows.length - visible.length;
    const single = state.range.rows === 1 && state.range.columns === 1;
    const checked =
      !result.incomplete && !hiddenMatches && (!more || req.checked === true);
    const candidate =
      !access &&
      single &&
      direction === "dependents" &&
      !protectedCell(state, selection);
    const write = candidate && (!hidden.size || checked);
    const supported = new Map<string, boolean>();
    const matches = visible.map((m) => {
      const { token, ...edge } = m;
      return Object.freeze({
        ...edge,
        ...(token !== undefined && !hidden.has(m.area.sheetId) && { token }),
        label: label(book, inputs ? m.area : cellArea(m.owner)),
        via: Object.freeze(
          m.path
            .slice(0, -1)
            .map((at) =>
              hidden.has(at.sheetId)
                ? "Hidden worksheet"
                : label(book, cellArea(at)),
            ),
        ),
        editable: write && direct(state, m, supported),
      });
    });
    let message: string | undefined;
    if (candidate && !write && !result.incomplete && !hiddenMatches && more)
      message =
        "Check the remaining matches for hidden targets before replacing references. Choose First matches to return.";
    if (!matches.length && !hiddenMatches) {
      if (!inputs) message = "No matching formulas found.";
      else if (result.incomplete) message = "No resolved references available.";
      else {
        const v = stored(state, selection);
        message =
          typeof v === "object" && "formula" in v
            ? "This formula has no references."
            : "This cell has no formula.";
      }
    }
    const page = Object.freeze({
      direction,
      label: name(book, sheetId) + area,
      revision,
      matches: Object.freeze(matches),
      ...(hiddenMatches ? { hiddenMatches } : {}),
      more,
      incomplete: result.incomplete,
      cycle:
        downstream && !more && (result.cycle || !result.incomplete)
          ? result.cycle
          : undefined,
      message,
    });
    check(req);
    if (updates !== generation) throw Error(expired);
    current = {
      page,
      request: {
        ...req,
        checked,
        hiddenMatches,
        start: start + rows.length,
        cursor: result.cursor,
      },
    };
    return page;
  }
  // Only an unrestricted, explicitly authored presenter can rewrite
  // occurrences. Filtered inspections never expose this capability.
  function preview(
    page: FormulaTracePage,
    matches: readonly TraceMatch[],
    destination: string,
  ): FormulaTraceReview {
    const req = assertPage(page);
    if (!Array.isArray(matches) || !matches.length || matches.length > limit)
      throw Error("Choose one or more occurrences on this page.");
    const selected = Array.from(
      { length: matches.length },
      (_, i) => matches[i],
    );
    if (new Set(selected).size !== selected.length)
      throw Error("Choose each occurrence only once.");
    for (const match of selected) {
      if (!page.matches.includes(match)) throw Error(expired);
      if (!match.editable)
        throw Error("Choose direct references to a single local cell.");
    }
    const { state } = req;
    const { sheetId, selection, revision, book } = state;
    if (
      typeof destination !== "string" ||
      !/^[a-zA-Z]{1,3}[1-9]\d{0,6}$/.test(destination)
    )
      throw Error("Enter a local address such as B2.");
    const to = { sheetId, ...parseAddress(destination.toUpperCase()) };
    if (protectedCell(state, to) || mergeAt(book, to))
      throw Error("Choose an editable, unmerged cell.");
    assertPage(page);
    cancelPreview();
    const proposal = session.protect(() =>
      editor.previewReferences({
        kind: "retarget",
        revision,
        from: { sheetId, ...selection },
        to,
        ids: selected.map((m) => m.id),
      }),
    );
    if (!proposal) throw Error(expired);
    const { token, formulas, excluded } = proposal;
    if (current?.page !== page || disposed) {
      editor.cancelReferences(token);
      throw Error(expired);
    }
    pending = token;
    let canceled = false;
    return Object.freeze({
      formulas,
      excluded,
      cancel() {
        canceled = true;
        if (pending === token) cancelPreview();
      },
      apply() {
        if (pending !== token) throw Error(expired);
        assertPage(page);
        pending = undefined;
        // A host validator can close the inspector. Check last, before
        // publication, and never keep this view alive in undo history.
        const release = editor.registerValidator((_, book) => {
          if (
            book === state.book &&
            (canceled || disposed || session.closed() || current?.page !== page)
          )
            throw Error(expired);
          return [];
        });
        try {
          let revision: number | undefined;
          session.protect(() => {
            revision = editor.commitReferences(token);
          });
          return revision!;
        } catch (error) {
          editor.cancelReferences(token);
          if (
            error instanceof Error &&
            error.message === "Expired reference preview"
          )
            throw Error(
              "This review was superseded. Review your changes again.",
              { cause: error },
            );
          throw error;
        } finally {
          release();
        }
      },
    });
  }
  return Object.freeze({
    /** Propose a local address for the selected direct matches. Only offered
     * on an unrestricted presenter. Applying after a selection change, any
     * newer preview or disposal throws without writing. */
    preview: access ? undefined : preview,
    /** Inspect the active selection. Precedents require exactly one cell. */
    read(direction: TraceDirection, downstream = false) {
      if (disposed) throw Error("Formula trace disposed");
      if (direction !== "precedents" && direction !== "dependents")
        throw Error("Unknown trace direction");
      const generation = invalidate();
      const state = session.current();
      formulaSession(p, state);
      const {
        range: { row, column, rows, columns },
        sheetId,
        selection,
        revision,
      } = state;
      const version = access?.version() ?? 0;
      const area = region({
        top: row,
        left: column,
        bottom: row + rows - 1,
        right: column + columns - 1,
      });
      let inputs: DependencyPage | undefined;
      if (direction === "precedents") {
        if (rows !== 1 || columns !== 1 || downstream)
          throw Error("Select one cell to see its precedents.");
        inputs = inspector.precedents({ ...selection, sheetId }, revision);
      }
      return load(
        {
          state,
          version,
          direction,
          downstream,
          area,
          inputs,
          start: 0,
        },
        generation,
      );
    },
    /** Return to the first page of the exact same query. Once the final
     * page confirms that no targets are hidden or unresolved, earlier
     * occurrences can be reviewed for replacement. Consumes the old page.
     * @throws Error if the page, selection or policy has expired. */
    first(page: FormulaTracePage) {
      const req = assertPage(page);
      return load(
        { ...req, start: 0, hiddenMatches: 0, cursor: undefined },
        invalidate(),
      );
    },
    /** Consume the next page. A consumed page cannot be used again. */
    next(page: FormulaTracePage) {
      const req = assertPage(page);
      if (!page.more) throw Error("No more references");
      return load(req, invalidate());
    },
    /** Select a dependent owner or precedent range. A restricted inspector
     * stays on the active sheet. Refuse redirection through a merge. */
    jump(page: FormulaTracePage, match: TraceMatch) {
      const req = assertPage(page);
      if (!page.matches.includes(match)) throw Error(expired);
      const { sheetId, top, left, bottom, right } =
        page.direction === "precedents" ? match.area : cellArea(match.owner);
      // Activating a sheet first restores its previous selection, which may
      // itself be outside a restricted reader's scope.
      if (access && sheetId !== req.state.sheetId)
        throw Error("Cross-sheet navigation requires an unrestricted view");
      const target = {
        row: top,
        column: left,
        rows: bottom - top + 1,
        columns: right - left + 1,
      };
      const { book } = req.state;
      const end = mergeAt(book, { sheetId, row: bottom, column: right });
      if (
        expandRange(book, sheetId, target) !== target ||
        (end && (end.column !== right || end.row !== bottom))
      )
        throw Error("This reference intersects a merged cell");
      // A host listener may start a draft during activation. Never discard it
      // by blindly continuing to the next part of a range selection.
      function step(fn: () => void) {
        const generation = viewUpdates;
        fn();
        const state = p.getSnapshot();
        check({ ...req, state });
        if (
          state.book !== req.state.book ||
          state.sheetId !== sheetId ||
          viewUpdates > generation + 1
        )
          throw Error(expired);
      }
      if (sheetId !== req.state.sheetId) step(() => p.activate(sheetId));
      if (top === 0 && bottom === 1048575) {
        step(() => {
          if (!p.selectColumn(left)) throw Error("Cannot select this column");
        });
        if (left !== right)
          step(() => {
            if (!p.selectColumn(right, true))
              throw Error("Cannot select these columns");
          });
      } else {
        step(() => p.select({ row: top, column: left }));
        if (top !== bottom || left !== right)
          step(() => p.extend({ row: bottom, column: right }));
      }
    },
    /** Release the page and subscription. Leaves the presenter and calculation alive. */
    dispose() {
      if (disposed) return;
      disposed = true;
      invalidate();
      stop();
    },
  });
}
/** A live inspector bound to one presenter. */
export type FormulaTrace = ReturnType<typeof createFormulaTrace>;

import type { ChangeTarget } from "./changes.js";
import { authorize } from "./copy-workbook.js";
import { createDirtyTracker } from "./dirty.js";
import {
  address,
  type Cell,
  type WorkbookEditor,
  type WorkbookPresenter,
} from "./index.js";
import { formulaSession } from "./formula-session.js";
import { mergeAt } from "./layout.js";
import {
  readStoredCell,
  visibleSheetById,
  isVisible,
  sheetById,
  type StoredValue,
  type Workbook,
} from "./workbook.js";

/** Only change observation and immutable reads are needed, including on imported workbooks. */
export type WorksheetChangeSource = Pick<
  WorkbookEditor,
  "getWorkbook" | "getChangeRevision" | "subscribeChanges"
>;

/** A bounded, display-only comparison. Pass the original object to jump. */
export type ChangedCell = Readonly<
  Cell & {
    sheetId: string;
    address: string;
    previous: string;
    current: string;
  }
>;

function short(text: string) {
  return text.length > 120 ? text.slice(0, 119) + "…" : text;
}
function describe(value: StoredValue | undefined, formulas: boolean): string {
  if (value === undefined) return "Blank";
  if (typeof value === "string") return short(JSON.stringify(short(value)));
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  if (typeof value === "number") return String(value);
  if ("error" in value) return short(value.error);
  if (value.cached !== undefined)
    return (
      "Protected formula (cached " +
      describe(value.cached, false) +
      ", possibly stale)"
    );
  return formulas ? short("=" + value.formula) : "Protected formula";
}

type View = ReturnType<WorkbookPresenter["getSnapshot"]>;

/** Compare the current workbook with its state at registration or last acceptance.
 * Create one review per document. Values use physical coordinates across structural edits.
 * Derived results are excluded. Metadata changes are workbook flags. Use an editor
 * and its own presenter. Dispose the review before the presenter.
 * @example
 * ```ts
 * const changes = createWorksheetChanges(editor, presenter);
 * const snapshot = changes.getSnapshot();
 * const rows = changes.list(presenter.getSnapshot().sheetId);
 * if (rows.length) changes.jump(rows[0]);
 * // Only after user confirmation. This does not save a file.
 * changes.accept(snapshot);
 * changes.dispose();
 * ```
 */
export function createWorksheetChanges(
  source: WorksheetChangeSource,
  presenter: WorkbookPresenter,
) {
  const book = source.getWorkbook();
  if (
    presenter.isDisposed() ||
    presenter.getSnapshot().book !== book ||
    source.getChangeRevision() !== book.revision
  )
    throw Error("Use a live presenter and its own workbook");
  // Keep the baseline by immutable reference. On disposal even a retained
  // review handle releases the source, presenter and both workbook revisions.
  let context:
    | {
        source: WorksheetChangeSource;
        presenter: WorkbookPresenter;
        baseline: Workbook;
      }
    | undefined = { source, presenter, baseline: book };
  const hidden = new Set(
    book.sheets.filter((s) => !isVisible(s)).map((s) => s.id),
  );
  // Follow the same ordered feed as the dirty tracker. Reading the latest
  // workbook here can skip a hide when an earlier subscriber already undid it.
  // Apply the delta before the tracker publishes this revision's counts.
  // Resolve the editor through context so retaining a closed review cannot
  // retain its document. Disposal stops the tracker before clearing context.
  const tracker = createDirtyTracker({
    getChangeRevision: () => context!.source.getChangeRevision(),
    subscribeChanges(listener) {
      return context!.source.subscribeChanges((batch) => {
        const delta = batch.sheet;
        if (delta?.action === "visibility") {
          if (delta.value === "hidden") hidden.add(delta.id);
          else hidden.delete(delta.id);
        }
        listener(batch);
      });
    },
  });
  const listeners = new Set<() => void>();
  let marked = false;
  let issued = new WeakSet<ChangedCell>();
  function capture() {
    let hiddenCells = 0;
    for (const id of hidden) hiddenCells += tracker.sheetCount(id);
    return Object.freeze({ ...tracker.getSnapshot(), hiddenCells, marked });
  }
  let state = capture(),
    notified = state;
  function reading() {
    const book = context?.source.getWorkbook();
    if (
      !context ||
      context.presenter.isDisposed() ||
      book?.revision !== state.revision
    )
      return;
    const view = context.presenter.getSnapshot();
    if (view.revision === state.revision && book !== view.book) return;
    return { view, book, ...context };
  }
  function live() {
    const now = reading();
    if (now && now.view.book === now.book) return now;
  }
  function notify() {
    if (notified === state || !live()) return;
    const stamp = (notified = state);
    for (const listener of [...listeners]) {
      // An earlier observer may already have published another revision.
      if (stamp !== state || !live()) break;
      if (!listeners.has(listener)) continue;
      try {
        listener();
      } catch {
        console.error("Change review subscriber failed");
      }
    }
  }
  function publish() {
    if (tracker.getSnapshot().saving) return;
    state = capture();
    issued = new WeakSet();
    notify();
  }
  // The change feed precedes presenter refresh. Update the comparison for
  // feed readers immediately, but wait for the view before notifying the UI.
  let stop: (() => void) | undefined = presenter.subscribe(notify);
  tracker.subscribe(publish);
  function canRead(
    p: WorkbookPresenter,
    snapshot: View,
    sheetId: string,
    at: Cell,
    formulas: boolean,
  ) {
    if (formulas && !snapshot.canEditFormulas) return false;
    try {
      if (
        formulas &&
        formulaSession(p, snapshot).entry.editor.getWorkbook() !== snapshot.book
      )
        return false;
      authorize(
        p,
        {
          format: "json",
          representation: "raw",
          headers: false,
          safe: true,
          formulas,
        },
        {
          snapshot,
          sheet: sheetById(snapshot.book, sheetId),
          rows: [at.row],
          columns: [at.column],
        },
      );
      return true;
    } catch {
      return false;
    }
  }
  function list(sheetId: string, limit = 100): readonly ChangedCell[] {
    if (!Number.isInteger(limit) || limit < 0 || limit > 100)
      throw RangeError("Choose up to 100 changes");
    const now = reading(),
      stamp = state;
    if (!now) return [];
    const { view, book, baseline, presenter: p } = now;
    const before = sheetById(baseline, sheetId),
      after = visibleSheetById(book, sheetId);
    if (!after) return [];
    const cells: ChangedCell[] = [];
    const valid = () =>
      state === stamp &&
      context !== undefined &&
      !p.isDisposed() &&
      p.getSnapshot() === view;
    for (const { row, column } of tracker.listSheet(sheetId, limit)) {
      const at = { sheetId, row, column };
      let previous = "Protected",
        current = previous;
      // The change feed can run before a policy sees the new revision.
      const allowed =
        view.book === book && canRead(p, view, sheetId, at, false);
      if (!valid()) return [];
      if (allowed) {
        const old = before && readStoredCell(before, at),
          value = readStoredCell(after, at);
        const formulas =
          [old, value].some((v) => typeof v === "object" && "formula" in v) &&
          canRead(p, view, sheetId, at, true);
        if (!valid()) return [];
        previous = describe(old, formulas);
        current = describe(value, formulas);
      }
      cells.push(
        Object.freeze({ ...at, address: address(at), previous, current }),
      );
    }
    cells.forEach((cell) => issued.add(cell));
    return Object.freeze(cells);
  }
  function current(expected: typeof state) {
    const now = live();
    if (
      now &&
      expected === state &&
      now.view.revision === expected.revision &&
      now.view.mode === "navigate"
    )
      return now;
  }
  return {
    /** Stable external-store snapshot. The total includes all changed cells.
     * hiddenCells counts the subset omitted from ordinary review and navigation. */
    getSnapshot: () => state,
    /** Listen for net changes, new comparison baselines or marker visibility. */
    subscribe(listener: () => void) {
      if (!context) throw Error("Change review closed");
      const notify = () => listener();
      listeners.add(notify);
      return () => {
        listeners.delete(notify);
      };
    },
    /** Count dirty coordinates on a visible sheet. Unknown or hidden sheets return zero. */
    sheetCount(sheetId?: string) {
      return sheetId !== undefined && hidden.has(sheetId)
        ? 0
        : tracker.sheetCount(sheetId);
    },
    /** Test one visible cell. Independent of the marker toggle. */
    hasCell(cell: ChangeTarget) {
      if ("id" in cell) return tracker.hasCell(cell);
      const { sheetId, row, column } = cell;
      return (
        (sheetId === undefined || !hidden.has(sheetId)) &&
        tracker.hasCell({ sheetId, row, column })
      );
    },
    /** Enable optional cell decorations for this document. Defaults to false. */
    setMarked(enabled: boolean) {
      if (!live() || marked === enabled) return;
      marked = enabled;
      publish();
    },
    /** Read up to 100 details per visible sheet. Formula text needs trusted entry and
     * an explicit raw JSON copy grant. Other formulas show protected or cached text.
     * @throws RangeError for limits outside the integer range 0 to 100.
     */
    list,
    /** Select a current result or its merged anchor. Refuses stale rows, drafts and paste reviews. */
    jump(entry: ChangedCell) {
      const stamp = state;
      const now = current(stamp);
      if (
        !now ||
        !issued.has(entry) ||
        !visibleSheetById(now.book, entry.sheetId)
      )
        return false;
      const { presenter: p } = now;
      const at = mergeAt(now.view.book, entry) ?? entry;
      let updates = 0;
      const release = p.subscribe(() => {
        updates++;
      });
      try {
        if (now.view.sheetId !== entry.sheetId) {
          p.activate(entry.sheetId);
          if (updates !== 1 || current(stamp)?.view.sheetId !== entry.sheetId)
            return false;
        }
        updates = 0;
        p.select(at);
        const view = current(stamp)?.view;
        return (
          updates <= 1 &&
          view?.sheetId === entry.sheetId &&
          view.selection.row === at.row &&
          view.selection.column === at.column &&
          view.band.count === 1
        );
      } finally {
        release();
      }
    },
    /** Compare subsequent changes with this exact confirmed snapshot, including
     * undo across the boundary. Does not write a file or change undo history.
     */
    accept(expected: typeof state) {
      const now = current(expected);
      if (!now || !context || !expected.dirty) return false;
      let token;
      try {
        token = tracker.checkpoint();
      } catch {
        return false;
      }
      // Reading a host's revision can itself run application code.
      if (
        token.revision !== expected.revision ||
        current(expected)?.view !== now.view ||
        !context
      ) {
        tracker.fail(token);
        return false;
      }
      context.baseline = now.view.book;
      return tracker.acknowledge(token);
    },
    /** Detach subscriptions and release baseline and current workbook references. */
    dispose() {
      if (!stop) return;
      tracker.dispose();
      stop();
      stop = undefined;
      context = undefined;
      hidden.clear();
      listeners.clear();
      marked = false;
      state = capture();
    },
  };
}
/** A document-owned, browser-independent change review. */
export type WorksheetChanges = ReturnType<typeof createWorksheetChanges>;

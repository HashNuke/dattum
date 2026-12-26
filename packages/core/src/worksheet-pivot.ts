import {
  aggregatePivot,
  type PivotCell,
  type PivotDefinition,
  type PivotKey,
  type PivotReport,
} from "./pivot.js";
import {
  pivotField,
  pivotSource,
  readPivotSource,
  reportDisplay,
  type PivotSourceData,
  type WorksheetPivotField,
  type WorksheetPivotSource,
} from "./pivot-source.js";
import type { SourceRecord } from "./table-source.js";
import type { WorkbookPresenter } from "./workbook-presenter.js";
import { worksheetData } from "./worksheet-data.js";

/** Immutable local cross-tab. Rendering stays consistent even after a source edit. */
export type WorksheetPivotReport = PivotReport &
  Readonly<{
    /** Render a typed axis or detail value using its uniform source format. */
    label(field: string, key: PivotKey): string;
    /** Render a sum using compatible uniform measure formats, or a plain count. */
    display(cell: PivotCell): string;
  }>;

/** At most twenty contributors in sheet order, with their original typed values. */
export type PivotDetails = Readonly<{
  total: number;
  records: readonly SourceRecord[];
  /** Select this exact page member's current source row. Throws if stale. */
  jump(record: SourceRecord): void;
}>;

/** One authenticated sheet binding. Distinct choice offsets and contributor offsets are zero-based. */
export type WorksheetPivot = Readonly<{
  /** Local inclusive rectangle with a header row. */
  range: string;
  /** Count of all source records, including rows hidden in other views. */
  records: number;
  /** Source headers and types in worksheet order. */
  fields: readonly WorksheetPivotField[];
  /** Read up to 100 distinct filter values in first-seen order. Refresh after an edit. */
  choices(
    field: string,
    offset?: number,
  ): Readonly<{
    total: number;
    values: readonly Exclude<PivotKey, undefined>[];
  }>;
  /** Re-read changed cells and calculate the latest report. Rebind after shape or schema changes. */
  refresh(definition: PivotDefinition): WorksheetPivotReport;
  /** Constant-time test for a new revision, replaced report, closed controller or sheet change. */
  stale(report: WorksheetPivotReport): boolean;
  /** Page the latest report's contributors. Empty measures have no contributor. */
  details(
    report: WorksheetPivotReport,
    cell: PivotCell,
    offset?: number,
  ): PivotDetails;
  /** Retire the binding and release source rows. Safe to repeat. */
  dispose(): void;
}>;

function checkOffset(offset: number, total: number) {
  if (
    !Number.isInteger(offset) ||
    offset < 0 ||
    (offset !== 0 && offset >= total)
  )
    throw RangeError("Invalid page offset");
}
const rebind = "Source changed. Reopen the pivot table and check the range.";
const outdated = "Refresh the pivot table before using its records.";

/**
 * Summarize the full trusted source, independent of temporary list views.
 * Requires an idle presenter with authored formula entry. A range uses
 * one-based physical row labels as IDs. Named tables retain their record IDs.
 * Throws on mixed columns, cached formulas, calculation errors and stale reads.
 * A local report never changes the workbook or participates in file export.
 * @example
 * const pivot = createWorksheetPivot(presenter, {range:"A1:G9"});
 * const report = pivot.refresh({row:"Region",column:"Product",value:"Amount",aggregate:"sum"});
 * const contributors = pivot.details(report,report.total);
 * if (contributors.records.length) contributors.jump(contributors.records[0]);
 * pivot.dispose();
 */
export function createWorksheetPivot(
  presenter: WorkbookPresenter,
  source: WorksheetPivotSource,
): WorksheetPivot {
  const doc = worksheetData(presenter);
  const origin = doc.bind();
  const shape = doc.editor.getStructureRevision();
  const visit = doc.visit();
  const selected = pivotSource(source);
  let data: PivotSourceData | undefined = readPivotSource(origin, selected);
  doc.current(origin.state);
  const { fields, range } = data;
  let latest: WorksheetPivotReport | undefined;
  let cells = new WeakSet<PivotCell>();
  let distinct:
    { field: string; values: Exclude<PivotKey, undefined>[] } | undefined;
  let busy = false;
  let language: string | undefined;
  function unavailable() {
    return (
      doc.closed() ||
      doc.editor.getStructureRevision() !== shape ||
      visit !== doc.visit()
    );
  }
  function active() {
    const state = doc.current();
    if (unavailable()) throw Error(rebind);
    if (busy) throw Error("Pivot action in progress");
    return state;
  }
  function stale(report: WorksheetPivotReport) {
    return (
      !latest ||
      latest !== report ||
      unavailable() ||
      report.revision !== doc.editor.getChangeRevision() ||
      presenter.getSnapshot().format.locale !== language
    );
  }
  function check(report: WorksheetPivotReport) {
    const before = active();
    if (stale(report)) throw Error(outdated);
    return before;
  }
  function refresh(definition: PivotDefinition) {
    const before = active();
    busy = true;
    try {
      const next =
        data!.input.revision === before.revision
          ? data!
          : readPivotSource(doc.bind(), selected);
      if (
        next.fields.some(
          (f, i) => f.label !== fields[i]?.label || f.type !== fields[i].type,
        )
      )
        throw Error(rebind);
      const report = aggregatePivot(next.input, definition);
      const { filter, value, aggregate } = report.definition;
      if (filter) {
        const type = fields[pivotField(fields, filter.field)].type;
        if (
          filter.equals !== "" &&
          type !==
            (typeof filter.equals === "string" ? "text" : typeof filter.equals)
        )
          throw Error("Choose a filter value of the field's type.");
      }
      const measure = pivotField(fields, value);
      if (
        aggregate === "sum" &&
        ["text", "boolean"].includes(fields[measure].type)
      )
        throw Error("Sum requires a numeric field. Try Count.");
      const result = Object.freeze({
        ...report,
        ...reportDisplay(
          next,
          measure,
          aggregate === "count",
          before.format.locale,
        ),
      });
      // Read a caller's definition before publishing. Accessors can move the
      // selection, change the document, or close this binding synchronously.
      doc.current(before);
      if (unavailable()) throw Error(rebind);
      cells = new WeakSet([result.total, ...result.totals]);
      for (const row of result.rows) {
        cells.add(row.total);
        for (const cell of row.cells) cells.add(cell);
      }
      if (next !== data) distinct = undefined;
      data = next;
      language = before.format.locale;
      latest = result;
      return result;
    } finally {
      busy = false;
    }
  }
  function choices(field: string, offset = 0) {
    const state = active();
    if (state.revision !== data!.input.revision) throw Error(outdated);
    const index = pivotField(fields, field);
    // Keep only the most recent field's choices, even on a very wide source.
    if (distinct?.field !== field) {
      const unique = new Set<Exclude<PivotKey, undefined>>();
      for (const record of data!.input.records) {
        const value = record.values[index];
        if (value !== undefined) unique.add(value);
      }
      distinct = { field, values: Array.from(unique) };
    }
    const { values } = distinct;
    checkOffset(offset, values.length);
    return Object.freeze({
      total: values.length,
      values: Object.freeze(values.slice(offset, offset + 100)),
    });
  }
  function details(report: WorksheetPivotReport, cell: PivotCell, offset = 0) {
    check(report);
    if (!cells.has(cell)) throw Error("Choose a result in this report.");
    const total = cell.ids.length;
    checkOffset(offset, total);
    const { area } = data!;
    const records = Object.freeze(
      cell.ids.slice(offset, offset + 20).map(data!.resolve),
    );
    return Object.freeze({
      records,
      total,
      jump(record: SourceRecord) {
        const before = check(report);
        if (!records.includes(record) || data!.resolve(record.id) !== record)
          throw Error("Choose a record from this page.");
        busy = true;
        try {
          doc.select(before, { ...area, row: record.row, rows: 1 });
          if (stale(report)) throw Error(outdated);
        } finally {
          busy = false;
        }
      },
    });
  }
  return Object.freeze({
    fields,
    range,
    records: data.input.records.length,
    choices,
    refresh,
    stale,
    details,
    dispose() {
      doc.dispose();
      data = undefined;
      latest = undefined;
      distinct = undefined;
    },
  });
}

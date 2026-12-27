import { visualTarget } from "./cell-tools.js";
import {
  checkConditions,
  conditionalStyle,
  type ConditionalRule,
  type Conditions,
} from "./conditions.js";
import { address, type WorkbookPresenter } from "./index.js";
import { intersects, mergeAt } from "./layout.js";
import { regionAddress, worksheetData } from "./worksheet-data.js";
import { visibleSheets } from "./workbook.js";
import type { WorksheetWindow } from "./worksheet.js";

/** Comparison text can include a leading equals sign. New rules need a fill.
 * Omitting a fill or stop flag during editing preserves the current setting.
 */
export type ConditionalDraft = Readonly<{
  expression: string;
  /** Six-digit RGB including the leading #. */
  fill?: string;
  /** Skip lower priority rules if this rule matches. */
  stop?: boolean;
}>;

/** One rule in priority order, bound by identity to a live review.
 * The index is zero-based across the workbook. Use range for the local A1 label.
 */
export type ReviewedCondition = Readonly<{
  index: number;
  sheetName: string;
  range: string;
  rule: ConditionalRule;
  relation: "exact" | "overlap" | "other";
}>;

function label(area: WorksheetWindow) {
  return area.columns === 1 && area.rows === 1
    ? address(area)
    : regionAddress(area);
}

/**
 * Review conditional formatting in a trusted, formula-enabled worksheet.
 * New rules use the current physical selection and append at the lowest
 * priority. Editing an existing rule retains its range and priority.
 * A selection change, draft, workbook edit or disposal expires the review.
 * @throws Error if the presenter lacks formula entry or is editing.
 * @example
 * ```ts
 * const review = reviewConditionalFormatting(presenter);
 * const plan = review.preview({expression: review.anchor + ">=3", fill: "#D5F5E3"});
 * // Inspect plan.outcome and plan.range before deciding.
 * plan.apply();
 * review.dispose();
 * ```
 */
export function reviewConditionalFormatting(p: WorkbookPresenter) {
  const scope = worksheetData(p);
  const before = scope.current();
  const { book, sheetId, formatRange } = before;
  // A host can retain a pending application after closing its UI. Release
  // the presenter, immutable book and entry session through one owner.
  let context:
    | { scope: typeof scope; before: typeof before; p: WorkbookPresenter }
    | undefined = { scope, before, p };
  function active() {
    if (!context) throw Error("Conditional review closed");
    context.scope.current(context.before);
    return context;
  }
  const existing = book.conditions ?? [];
  let issue: string | undefined;
  try {
    visualTarget(before);
  } catch (error) {
    issue = (error as Error).message;
  }
  const range = label(formatRange);
  const names = new Map(
    visibleSheets(book).map((sheet) => [sheet.id, sheet.name]),
  );
  const rules: readonly ReviewedCondition[] = Object.freeze(
    // Keep the original indices for priority and exact removal. Hidden
    // rules still participate in the workbook limit and every commit.
    existing.flatMap((rule, index) => {
      const sheetName = names.get(rule.sheetId);
      if (sheetName === undefined) return [];
      const target = label(rule);
      return Object.freeze({
        index,
        sheetName,
        rule,
        range: target,
        relation:
          rule.sheetId !== sheetId
            ? "other"
            : range === target
              ? "exact"
              : intersects(rule, formatRange)
                ? "overlap"
                : "other",
      });
    }),
  );

  function check(item: ReviewedCondition, local = true) {
    active();
    // Rule objects can be equal, so neither expression text nor coordinates
    // are sufficient identity for destructive edits.
    if (!rules.includes(item)) throw Error("Choose a rule from this review.");
    if (local && item.rule.sheetId !== sheetId)
      throw Error("Go to the rule’s worksheet first.");
    return item.rule;
  }
  function commit(rules: Conditions) {
    const { scope, before } = active();
    return scope.commit(before, () =>
      scope.editor.setConditions(before.revision, rules),
    );
  }
  return {
    /** Ordered rules on visible worksheets, retaining workbook priority indices. */
    rules,
    /** Omitted rules that still count towards the workbook limit. */
    hiddenRules: existing.length - rules.length,
    /** Local address of the normalized, merge-aware selection. */
    range,
    /** Top-left coordinate for relative references in a new rule. */
    anchor: address(formatRange),
    /** Why this selection cannot accept a new rule, if applicable. */
    issue,
    /** Review a new rule, or edit the specified rule on this sheet.
     * Evaluates the first cell only and leaves the document and history intact.
     * A skipped comparison has a formula or error operand. Blocked means
     * an earlier matching rule stopped the evaluation.
     * @throws Error on an invalid expression, appearance, target, capacity or stale review.
     */
    preview(input: ConditionalDraft, item?: ReviewedCondition) {
      const { book } = active().before;
      const prior = item === undefined ? undefined : check(item);
      if (!prior && issue) throw Error(issue);
      if (!prior && existing.length >= 32)
        throw Error("A workbook can have up to 32 conditional rules.");
      const { expression, fill, stop } = input;
      if (typeof expression !== "string") throw Error("Enter a comparison.");
      if (!prior && fill === undefined) throw Error("Choose a fill color.");
      const index = item?.index ?? existing.length;
      const next = [...existing];
      const { row, column, rows, columns } = prior ?? formatRange;
      next[index] = {
        sheetId,
        row,
        column,
        rows,
        columns,
        expression:
          expression === prior?.expression
            ? expression
            : expression.trim().replace(/^=/, "").trim(),
        appearance: {
          ...prior?.appearance,
          ...(fill !== undefined && { fill }),
        },
        // Preserve the absence of an optional false flag on no-op edits.
        stop:
          stop === false && prior?.stop === undefined
            ? undefined
            : stop === undefined
              ? prior?.stop
              : stop,
      };
      const checked = checkConditions(book, next);
      const rule = checked[index];
      const result = conditionalStyle({ ...book, conditions: checked }, rule);
      const outcome = result.matches.includes(index)
        ? ("match" as const)
        : result.errors.includes(index)
          ? ("skipped" as const)
          : result.matches.some((i) => i < index && checked[i].stop)
            ? ("blocked" as const)
            : ("miss" as const);
      active();
      return Object.freeze({
        outcome,
        range: label(rule),
        anchor: address(rule),
        rule,
        appearance: result.appearance,
        /** Apply this exact validated preview to the original selection and revision.
         * Returns the resulting workbook revision. A no-op keeps the revision unchanged.
         */
        apply: () => commit(checked),
      });
    },
    /** Remove only the specified rule from the active sheet in one history step. */
    remove(item: ReviewedCondition) {
      check(item);
      return commit(existing.filter((_, i) => i !== item.index));
    },
    /** Go to the first cell of a rule on a visible worksheet. Return false if a host
     * observer interrupted navigation. Refresh the review after navigating. */
    goTo(item: ReviewedCondition) {
      const rule = check(item, false);
      const {
        scope,
        p,
        before: { book },
      } = active();
      const anchor = mergeAt(book, rule) ?? rule;
      let moves = 0;
      const release = p.subscribe(() => {
        moves++;
      });
      function current() {
        const view = p.getSnapshot();
        return (
          !scope.closed() &&
          moves <= 1 &&
          view.mode === "navigate" &&
          view.book === book &&
          scope.editor.getWorkbook() === book &&
          view.sheetId === rule.sheetId
        );
      }
      try {
        p.activate(rule.sheetId);
        if (!current()) return false;
        moves = 0;
        p.select(anchor);
        const { selection, band } = p.getSnapshot();
        return (
          current() &&
          band.count === 1 &&
          selection.row === anchor.row &&
          selection.column === anchor.column
        );
      } finally {
        release();
      }
    },
    /** Invalidate pending previews, including submissions still in host validation. */
    dispose() {
      context?.scope.dispose();
      context = undefined;
    },
  };
}
/** A selection-bound review returned by {@link reviewConditionalFormatting}. */
export type ConditionalReview = ReturnType<typeof reviewConditionalFormatting>;

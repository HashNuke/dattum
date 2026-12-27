import { columnName, type DeletionSummary, type Feedback } from "@dattam/core";

/** A destructive row or column change always gets its own decision. */
export function confirmDeletion(view: Feedback<DeletionSummary>) {
  return async (summary: DeletionSummary) => {
    const reply = await view.confirm({
      title: "Delete " + extent(summary) + "?",
      action: "Delete",
      message:
        "This changes entire rows or columns, including cells outside the selection.",
      detail: summary,
    });
    return reply === "accept" && !view.closed();
  };
}

function quantity(n: number, name: string) {
  return n.toLocaleString("en-US") + " " + name + (n === 1 ? "" : "s");
}
function extent({ axis, start, count }: DeletionSummary) {
  const name = (i: number) => (axis === "row" ? String(i + 1) : columnName(i));
  return count === 1
    ? axis + " " + name(start)
    : axis + "s " + name(start) + "–" + name(start + count - 1);
}

/** The effect summary belongs to deletion. The host shares presentation
 * and cancellation behavior across every kind of confirmation. */
export function DeletionEffects({ summary: s }: { summary: DeletionSummary }) {
  const g = s.geometry;
  const changes = [
    s.removedFormulas && quantity(s.removedFormulas, "formula") + " removed",
    s.rewrittenFormulas &&
      quantity(s.rewrittenFormulas, "formula") + " updated",
    g.shiftedFormats && quantity(g.shiftedFormats, "format range") + " moved",
    g.shiftedLayout &&
      (g.shiftedLayout === 1
        ? "1 merge or column width moved"
        : g.shiftedLayout.toLocaleString("en-US") +
          " merges or column widths moved"),
    g.removedMerges && quantity(g.removedMerges, "merge") + " removed",
    g.removedWidths && quantity(g.removedWidths, "column width") + " removed",
    g.removedFormats && quantity(g.removedFormats, "format range") + " removed",
    g.clippedFormats &&
      quantity(g.clippedFormats, "format range") + " shortened",
  ].filter(Boolean);

  return (
    <>
      <p>
        {s.removed ? (
          <>
            This removes{" "}
            <strong>{quantity(s.removed, "populated cell")}</strong> from{" "}
            <strong>{s.sheetName}</strong>
            {s.outside
              ? ", including " +
                s.outside.toLocaleString("en-US") +
                " outside the selection"
              : ""}
            .
          </>
        ) : (
          <>
            There are no populated cells to remove from{" "}
            <strong>{s.sheetName}</strong>.
          </>
        )}{" "}
        {s.moved
          ? quantity(s.moved, "cell") +
            (s.moved === 1 ? " shifts " : " shift ") +
            (s.axis === "row" ? "up." : "left.")
          : ""}
      </p>
      {changes.length > 0 && <p>{changes.join(" · ")}</p>}
      {!!s.unchangedFormulas && (
        <p>
          {quantity(s.unchangedFormulas, "other formula")} may recalculate
          without a change to the formula text.
        </p>
      )}
      {!!s.dynamicFormulas && (
        <p>
          Text addresses in INDIRECT stay unchanged in{" "}
          {quantity(s.dynamicFormulas, "formula")}.
        </p>
      )}
      {!!s.brokenFormulas && (
        <p className="confirmation-warning">
          {quantity(s.brokenFormulas, "formula")} will contain{" "}
          <strong>#REF!</strong>. XLSX download will be unavailable until you
          fix these references or undo the deletion.
        </p>
      )}
      <p>
        You can undo this deletion.
        {s.mayExpireUndo ? " Older undo steps may expire." : ""}
        {s.clearsRedo ? " This clears redo." : ""}
      </p>
    </>
  );
}

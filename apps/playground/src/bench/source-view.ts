import type { SourceReport } from "../../inventory/external/source-summary";
type Suite = SourceReport["suites"][number];
type Pair = Suite["pairs"][number];
const opened = (status: Pair["original"]) =>
  ["loaded", "warnings", "restricted", "restricted-warnings"].includes(status);

/** Slice the paired evidence before aggregation so that a generated file or
 * a different source format never changes the matched-copy denominator. */
export function sourceView(suites: Suite[], filter: string) {
  const rows = suites.filter((s) => !filter || s.name === filter);
  const totals = {
    files: 0,
    copies: 0,
    originals: 0,
    opened: 0,
    paired: 0,
    onlyOriginal: 0,
    onlyCopy: 0,
    noEligible: 0,
  };
  const groups = rows.flatMap(({ name, pairs, noEligible }) => {
    totals.noEligible += noEligible;
    return [...new Set(pairs.map((p) => p.kind))].map((kind) => {
      let files = 0,
        original = 0,
        saved = 0;
      for (const p of pairs) {
        if (p.kind !== kind) continue;
        files += p.files;
        const a = opened(p.original),
          b = opened(p.saved);
        if (a) original += p.files;
        if (b) saved += p.files;
        if (kind === "xlsx" && a !== b) {
          if (a) totals.onlyOriginal += p.files;
          else totals.onlyCopy += p.files;
        }
      }
      totals.files += files;
      totals.copies += saved;
      if (kind === "xlsx") {
        totals.originals += files;
        totals.opened += original;
        totals.paired += saved;
      }
      return { name, kind, files, original, saved };
    });
  });
  const count = (kind: Pair["kind"]) =>
    groups.reduce((n, row) => (row.kind === kind ? n + row.files : n), 0);
  return {
    ...totals,
    groups,
    rows,
    generated: count("generated"),
    fods: count("fods"),
  };
}

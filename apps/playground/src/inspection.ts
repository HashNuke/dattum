import type { XlsxImport } from "@dattum/xlsx";
import type {
  XlsxInspectionResult,
  XlsxOwner,
  XlsxPart,
  XlsxZip64,
  inspectXlsx,
} from "@dattum/xlsx/inspect";

type Source = Pick<XlsxImport, "observedParts"> & {
  original: ArrayBuffer;
  inspect: typeof inspectXlsx;
};
export const labels = {
  all: "All parts",
  cells: "Used for cells",
  structure: "Package structure",
  other: "Other parts",
  unreachable: "Unlinked",
  unknown: "Unresolved",
};
type Disposition = Exclude<keyof typeof labels, "all">;
type Item = Readonly<XlsxPart & { disposition: Disposition }>;
type Direction = "incoming" | "outgoing";
const pageSize = 20,
  linkPage = 5;

/** Only describe the physical archive that the worker actually inspected.
 * Earlier reports carried no evidence about the ZIP layout. */
function storageLabel(zip64?: XlsxZip64) {
  if (!zip64) return;
  const { directory, entries } = zip64;
  if (entries === 0) return directory ? "ZIP64 (directory only)" : "ZIP32";
  const count = entries === 1 ? "1 entry" : entries + " entries";
  return "ZIP64 (" + (directory ? "directory and " : "") + count + ")";
}

/** Own each inspection for the lifetime of one open view. Source observations
 * are meaningful only for the original bytes belonging to this import. */
export function createInspector({ original, observedParts, inspect }: Source) {
  const observations = new Set(observedParts.map((p) => p.path));
  const listeners = new Set<() => void>();
  let job: AbortController | undefined;
  let status: "loading" | "failed" | "ready" = "loading";
  let report: XlsxInspectionResult | undefined;
  let items: Item[] = [],
    matches: Item[] = [];
  let search = "",
    filter: keyof typeof labels = "all",
    offset = 0;
  let selected: Item | undefined;
  const starts = { incoming: 0, outgoing: 0 };
  function links(direction: Direction) {
    if (report?.status !== "indexed" || !selected) return;
    // A .rels stream describes its owner and is never a target itself.
    const owner = selected.owner ?? selected.index;
    const total = report.connectionCount(owner, direction);
    const start = starts[direction];
    return {
      total,
      offset: start,
      rows: report.connections(owner, direction, start, linkPage),
    };
  }
  function snapshot() {
    return {
      status,
      report,
      storage: storageLabel(report?.zip64),
      search,
      filter,
      total: matches.length,
      items: matches.slice(offset, offset + pageSize),
      offset,
      selected,
      incoming: links("incoming"),
      outgoing: links("outgoing"),
    };
  }
  let view = snapshot();
  function publish() {
    view = snapshot();
    for (const listener of listeners) listener();
  }
  function choose(part?: Item) {
    selected = part;
    starts.incoming = starts.outgoing = 0;
    publish();
  }
  function refresh(prefer?: Item) {
    const term = search.trim().toLowerCase();
    matches = items.filter(
      (item) =>
        (filter === "all" || filter === item.disposition) &&
        item.name.toLowerCase().includes(term),
    );
    const index = prefer ? Math.max(0, matches.indexOf(prefer)) : 0;
    offset = Math.floor(index / pageSize) * pageSize;
    choose(matches[index]);
  }
  function disposition(part: XlsxPart): Disposition {
    if (report?.status !== "indexed") return "unknown";
    if (part.reachable === false) return "unreachable";
    if (
      part.role === "manifest" ||
      part.role === "relationships" ||
      part.role === "directory"
    )
      return "structure";
    return observations.has(part.name) ? "cells" : "other";
  }
  function stop() {
    job?.abort();
    job = undefined;
  }
  async function start() {
    stop();
    const request = new AbortController();
    job = request;
    report = undefined;
    items = [];
    status = "loading";
    search = "";
    filter = "all";
    refresh();
    try {
      const result = await inspect(original, { signal: request.signal });
      if (job !== request) return;
      report = result;
      items = result.parts.map((part) => ({
        ...part,
        disposition: disposition(part),
      }));
      status = "ready";
    } catch {
      if (job !== request) return;
      status = "failed";
    }
    job = undefined;
    refresh(
      items.find((p) => p.role === "workbook" && p.disposition === "cells"),
    );
  }
  return {
    view: () => view,
    subscribe(fn: () => void) {
      listeners.add(fn);
      return () => {
        listeners.delete(fn);
      };
    },
    start,
    stop,
    filter(key: keyof typeof labels) {
      filter = key;
      refresh();
    },
    search(value: string) {
      search = value;
      refresh();
    },
    choose(index: number) {
      const part = items[index];
      if (part && view.items.includes(part)) choose(part);
    },
    follow(ref: XlsxOwner) {
      const part =
        ref === "package"
          ? items.find((p) => p.owner === "package")
          : items[ref];
      if (!part) return;
      search = "";
      filter = "all";
      refresh(part);
    },
    page(step: -1 | 1) {
      const next = offset + step * pageSize;
      if (next < 0 || next >= matches.length) return;
      offset = next;
      choose(matches[offset]);
    },
    connections(direction: Direction, step: -1 | 1) {
      const next = starts[direction] + step * linkPage;
      if (next < 0 || next >= (view[direction]?.total ?? 0)) return;
      starts[direction] = next;
      publish();
    },
  };
}
export type Inspector = ReturnType<typeof createInspector>;

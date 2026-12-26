import {
  numberFormats,
  type NumberFormatCode,
  type FormatRange,
  type Cell,
} from "@dattam/core";
import { type Parts, scan, sheetNS, relNS, attribute } from "./xml.js";

// Avoid treating locale-dependent short dates (14) as ISO dates.
const builtins = new Map<number, NumberFormatCode>([
  [0, "General"],
  [2, "0.00"],
  [4, "#,##0.00"],
  [9, "0%"],
  [10, "0.00%"],
]);
function recognize(source: string) {
  const code = source.replace(/^\[\$-409\]/i, "");
  if (code === String.raw`\$#,##0.00` || code === "[$$-409]#,##0.00")
    return '"$"#,##0.00';
  if (code === String.raw`yyyy\-mm\-dd`) return "yyyy-mm-dd";
  return numberFormats.find((known) => known === code);
}
function index(s: string) {
  if (!/^\d{1,5}$/.test(s) || Number(s) > 65535)
    throw Error("Invalid style index");
  return Number(s);
}
export function numericStyles(
  parts: Parts,
  links: Map<string, { type: string; target: string }>,
  warnings: Set<string>,
) {
  const path = "xl/styles.xml";
  const targets = [...links.values()].filter(
    (r) => r.type === relNS + "/styles",
  );
  if (
    targets.length !== Number(parts.has(path)) ||
    targets.some((r) => !["styles.xml", "/" + path].includes(r.target))
  )
    throw Error("Invalid styles relationship");
  const codes = new Map<number, NumberFormatCode | undefined>(builtins),
    xfs: (NumberFormatCode | undefined)[] = [];
  if (parts.has(path)) {
    warnings.add(
      "Only recognized cell number formats are read. Other style metadata is omitted.",
    );
    scan(parts, path, sheetNS, "styleSheet", (node, tag) => {
      if (node === "styleSheet/numFmts/numFmt") {
        const id = index(attribute(tag, "numFmtId"));
        if (id < 164 || codes.has(id))
          throw Error("Invalid custom number format index");
        codes.set(id, recognize(attribute(tag, "formatCode")));
      } else if (node === "styleSheet/cellXfs/xf") {
        if (xfs.length >= 65536) throw Error("Too many cell styles");
        xfs.push(
          ["0", "false"].includes(tag.attributes.applyNumberFormat?.value)
            ? undefined
            : codes.get(index(tag.attributes.numFmtId?.value ?? "0")),
        );
      }
    });
  }
  // Consecutive rows with the same column format share one range.
  const ranges: FormatRange[] = [],
    last = new Map<string, number>();
  let exceeded = false,
    currentSheet = "";
  const defaults = new Map<number, NumberFormatCode>();
  function room() {
    if (ranges.length >= 1024) {
      warnings.add(
        "Number format range limit exceeded. All numeric styles omitted.",
      );
      exceeded = true;
      ranges.length = 0;
    }
    return !exceeded;
  }
  function lookup(s?: string) {
    const code = xfs[index(s ?? "0")];
    if (!code)
      warnings.add(
        "Unsupported number format or cell style. Showing raw values.",
      );
    return code ?? "General";
  }
  return {
    column(sheetId: string, column: number, columns: number, style: string) {
      const code = lookup(style);
      if (sheetId !== currentSheet) {
        defaults.clear();
        currentSheet = sheetId;
      }
      for (let i = column; i < column + columns; i++) defaults.set(i, code);
      if (code === "General" || !room()) return;
      ranges.push({ sheetId, row: 0, column, columns, rows: 1048576, code });
    },
    add(sheetId: string, at: Cell, s?: string) {
      const inherited =
        sheetId === currentSheet ? defaults.get(at.column) : undefined;
      // Calc distinguishes a missing XF (inherit) from an explicit zero
      // (use the normal XF). A General exception must survive this read.
      if (s === undefined && (inherited || !xfs.length)) return;
      const code = lookup(s);
      if (code === (inherited ?? "General") || exceeded) return;
      const key = sheetId + ":" + at.column;
      const previous = last.get(key);
      if (previous !== undefined) {
        const r = ranges[previous];
        if (r.code === code && r.row + r.rows === at.row) {
          ranges[previous] = { ...r, rows: r.rows + 1 };
          return;
        }
      }
      if (!room()) return;
      last.set(key, ranges.length);
      ranges.push({ sheetId, ...at, code, rows: 1, columns: 1 });
    },
    ranges,
  };
}

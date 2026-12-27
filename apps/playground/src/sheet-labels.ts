type SheetName = Readonly<{ id: string; name: string }>;

/** Keep tabs and source addresses distinguishable when an accessible name
 * collapses repeated whitespace. Use the same one-based position in both. */
export function sheetLabels(sheets: readonly SheetName[]) {
  const names = sheets.map((s) => s.name.trim().replace(/\s+/gu, " "));
  const positions =
    new Set(names).size === names.length
      ? undefined
      : new Map(sheets.map((s, i) => [s.id, i + 1]));
  return ({ id, name }: SheetName, range?: string) => {
    const prefix = positions ? positions.get(id) + " · " : "";
    if (!range) return prefix + name;
    const label = /^[a-z_][a-z0-9_]*$/i.test(name)
      ? name
      : "'" + name.replaceAll("'", "''") + "'";
    return prefix + label + "!" + range;
  };
}

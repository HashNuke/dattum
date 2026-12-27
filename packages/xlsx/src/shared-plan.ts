import { requireProfile } from "./preserve-xml.js";

/** Assign one index per exact string in final worksheet traversal order.
 * A numeric slot reuses an entire original si, including its XML spelling.
 * A string slot is a new label. Each pass and the hole cursor are linear. */
export function planSharedStrings(
  original: readonly string[],
  wanted: ReadonlySet<string>,
) {
  const slots: (number | string)[] = [];
  const positions = new Map<string, number>();
  for (const [i, text] of original.entries()) {
    requireProfile(!positions.has(text), "package");
    positions.set(text, i);
    if (wanted.has(text)) slots[i] = i;
  }
  for (const name of positions.keys())
    if (!wanted.has(name)) positions.delete(name);

  let hole = 0;
  function place(text: string, entry: number | string) {
    while (slots[hole] !== undefined) hole++;
    positions.set(text, hole);
    slots[hole++] = entry;
  }
  for (const name of wanted) if (!positions.has(name)) place(name, name);

  // New labels take vacant slots first. If the table shrank, move only
  // surviving tail entries. Shifting every later reference is unnecessary.
  for (let i = original.length - 1; i >= wanted.size; i--)
    if (slots[i] !== undefined) place(original[i], i);
  slots.length = wanted.size;
  return { slots, positions };
}

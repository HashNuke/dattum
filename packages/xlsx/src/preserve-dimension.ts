import type { Cell } from "@dattum/core";
import { bounds, contains, describe } from "./dimensions.js";
import { requireProfile, type Edit, type ElementSpan } from "./preserve-xml.js";

/** Bounded proof per worksheet, in physical sheet order. An absent tag
 * must remain absent. Keep no slices of the decoded worksheet alive. */
export type SavedDimension =
  | Readonly<{
      start: number;
      bytes: Uint8Array;
    }>
  | undefined;

const encoder = new TextEncoder();

/** Called for a direct, correctly placed dimension in the worksheet
 * vocabulary. The XML parser has already decoded entities in attributes.
 * Check the original spelling, including any otherwise invisible content. */
export function preservedDimension(node: ElementSpan, edit: Edit) {
  const attrs = node.tag.attributes;
  requireProfile(
    node.end - node.start <= 256 &&
      node.content === node.close &&
      Object.keys(attrs).length === 1 &&
      attrs.ref &&
      !attrs.ref.uri,
    "worksheet",
  );
  const xml = edit.source.slice(node.start, node.end);
  const ref = attrs.ref.value;
  const box = bounds(ref);
  requireProfile(
    !xml.includes("&") && box && describe(box) === ref,
    "worksheet",
  );
  const { start, end } = box;
  const saved = { start: node.start, bytes: encoder.encode(xml) };
  // Every emitted c must fit and each of the four supplied edges must
  // actually touch a record. The two named corners can both be empty.
  let top = false,
    bottom = false,
    left = false,
    right = false;
  return {
    record(cell: Cell) {
      requireProfile(contains(box, cell), "worksheet");
      top ||= cell.row === start.row;
      bottom ||= cell.row === end.row;
      left ||= cell.column === start.column;
      right ||= cell.column === end.column;
    },
    finish() {
      requireProfile(top && bottom && left && right, "worksheet");
      return saved;
    },
  };
}

/** Return the count only once the reopened file proves the same original
 * tags. An edit cannot precede this header or change its lexical form. */
export function verifyDimensions(
  original: readonly SavedDimension[],
  reopened: readonly SavedDimension[],
) {
  requireProfile(original.length === reopened.length, "verification");
  let count = 0;
  for (const [i, before] of original.entries()) {
    const after = reopened[i];
    if (!before) {
      requireProfile(!after, "verification");
      continue;
    }
    requireProfile(
      after &&
        before.start === after.start &&
        before.bytes.length === after.bytes.length &&
        before.bytes.every((b, j) => b === after.bytes[j]),
      "verification",
    );
    count++;
  }
  return count;
}

import { parseAddress } from "@dattam/core";

/** Normalize one local A1 entry. Dollar signs lock copied references but
 * have no effect when navigating to a single absolute location. */
export function parseDestination(input: string) {
  const cell = /^\$?([A-Za-z]{1,3})\$?([1-9][0-9]{0,6})$/.exec(input.trim());
  if (cell) {
    try {
      return parseAddress(cell[1].toUpperCase() + cell[2]);
    } catch {
      /* Present the same correction for malformed and out-of-bounds input. */
    }
  }
  throw RangeError("Use an address from A1 through XFD1048576.");
}

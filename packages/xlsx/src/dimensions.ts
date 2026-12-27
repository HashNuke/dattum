import { address, parseAddress, type Cell } from "@dattum/core";

/** A worksheet's optional dimension element, independent of the cell records.
 * Invalid data is represented by a bounded reason. The source token may
 * contain arbitrary text and is never copied into the report. */
export type XlsxDimensionDeclaration = Readonly<
  | { status: "absent" }
  | { status: "valid"; ref: string }
  | { status: "invalid"; reason: "malformed" | "misplaced" | "duplicate" }
>;

/** Facts about the original XML before blank cells are dropped or reports
 * reconstructed. Neither rectangle controls the editor's size. */
export type XlsxSheetDimension = Readonly<{
  /** Local sheet identity, including hidden worksheets. */
  sheetId: string;
  /** Optional worksheet dimension as interpreted on import. */
  declaration: XlsxDimensionDeclaration;
  /** Smallest rectangle around explicit cell records, or null if none.
   * Row and column formatting can extend beyond those records. */
  cellRecords: string | null;
  /** The first content record outside a valid declaration in row order,
   * falling back to the first blank record. A corner need not be occupied. */
  outside?: Readonly<{ address: string; kind: "content" | "blank" }>;
}>;

type Bounds = { start: Cell; end: Cell };

export function describe({ start, end }: Bounds) {
  const first = address(start),
    last = address(end);
  return first === last ? first : first + ":" + last;
}

/** ECMA-376 Part 1 §18.3.1.35 and MS-OI29500 §2.1.1090. Reject long
 * tokens before splitting. A whole sheet can be described in 21 bytes. */
export function bounds(text: string | undefined): Bounds | undefined {
  if (typeof text !== "string" || text.length > 21) return;
  const pair = text.split(":");
  if (pair.length > 2) return;
  try {
    const start = parseAddress(pair[0]);
    const end = pair.length === 2 ? parseAddress(pair[1]) : start;
    if (start.row <= end.row && start.column <= end.column)
      return { start, end };
  } catch {
    // An invalid advisory ref does not invalidate real cell coordinates.
  }
}

export function contains({ start, end }: Bounds, at: Cell) {
  return (
    at.row >= start.row &&
    at.row <= end.row &&
    at.column >= start.column &&
    at.column <= end.column
  );
}

/** Bound a sparse stream of physical cell records in constant space. Both
 * corners of the result can be empty. Do not retain any record. */
export function recordBounds() {
  let top = Infinity,
    left = Infinity,
    bottom = -1,
    right = -1;
  return {
    add(position: Cell) {
      const { row, column } = position;
      top = Math.min(top, row);
      left = Math.min(left, column);
      bottom = Math.max(bottom, row);
      right = Math.max(right, column);
    },
    ref() {
      return bottom < 0
        ? null
        : describe({
            start: { row: top, column: left },
            end: { row: bottom, column: right },
          });
    },
  };
}

const tag = "worksheet/dimension";

/** Observe only the selected XML paths from scan(). Keep constant state
 * per worksheet, including when a single record is at XFD1048576. */
export function observeDimensions(sheetId: string) {
  let declaration: XlsxDimensionDeclaration = { status: "absent" };
  let saved: Bounds | undefined,
    passed = false,
    inside = false;
  const records = recordBounds();
  let witness: XlsxSheetDimension["outside"];

  function invalid(reason: "malformed" | "misplaced" | "duplicate") {
    if (
      declaration.status === "invalid" &&
      (declaration.reason === "duplicate" ||
        (declaration.reason === "misplaced" && reason === "malformed"))
    )
      return;
    declaration = { status: "invalid", reason };
    saved = undefined;
    witness = undefined;
  }
  return {
    open(path: string, ref?: string) {
      if (inside) invalid("malformed");
      if (path === tag) {
        inside = true;
        if (declaration.status !== "absent") invalid("duplicate");
        else if (passed) invalid("misplaced");
        else {
          saved = bounds(ref);
          if (saved) declaration = { status: "valid", ref: describe(saved) };
          else invalid("malformed");
        }
      } else if (path === "worksheet/sheetPr") {
        if (declaration.status !== "absent") invalid("misplaced");
      } else if (
        !passed &&
        path.startsWith("worksheet/") &&
        path.indexOf("/", "worksheet/".length) === -1
      )
        passed = true;
    },
    close(path: string, text: string) {
      if (path !== tag) return;
      if (/[^ \t\n\r]/.test(text)) invalid("malformed");
      inside = false;
    },
    record(position: Cell, content: boolean) {
      records.add(position);
      if (
        saved &&
        (!witness || (content && witness.kind === "blank")) &&
        !contains(saved, position)
      )
        witness = {
          address: address(position),
          kind: content ? "content" : "blank",
        };
    },
    finish(): XlsxSheetDimension {
      return Object.freeze({
        sheetId,
        declaration: Object.freeze(declaration),
        cellRecords: records.ref(),
        ...(witness && { outside: Object.freeze(witness) }),
      });
    },
  };
}

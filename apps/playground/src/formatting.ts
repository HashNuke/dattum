import {
  createWorkbook,
  createSpreadsheet,
  createWorkbookPresenter,
  numberFormatAt,
  conditionalStyle,
  mergeAt,
  columnWidthAt,
  appearanceAt,
  type CellAppearance,
  projectWorksheet,
  readStoredCell,
  type NumberFormatCode,
  type StoredCell,
} from "@dattum/core";
const sheetId = "sales";
function session(cells: Iterable<StoredCell>, system: 1900 | 1904) {
  const editor = createSpreadsheet({
    workbook: createWorkbook([{ id: sheetId, name: "Sales", cells }], system),
  });
  const presenter = createWorkbookPresenter(editor);
  return { editor, presenter, dispose: () => presenter.dispose() };
}
export function formatDemo(system: 1900 | 1904) {
  const data = [
    ["Share", "Amount", "Date", "Time"],
    [0.125, 1234.5, system === 1900 ? 60 : 0, 0.5],
    [0.275, -45.45, 61, 0.75],
    [0.6, 100, 43900, 0.125],
    ["15%", "$4.50", "1,234", true],
  ];
  const model = session(
    data.flatMap((values, row) =>
      values.map((value, column) => ({ row, column, value })),
    ),
    system,
  );
  const { editor, presenter } = model;
  editor.applyFormats(
    0,
    (["0.0%", '"$"#,##0.00', "yyyy-mm-dd", "hh:mm:ss"] as const).map(
      (code, column) => ({
        sheetId,
        row: 1,
        column,
        rows: 4,
        columns: 1,
        code,
      }),
    ),
  );
  // The fixture is the opening document, not a user edit.
  const initial = editor.getWorkbook();
  presenter.dispose();
  const live = createSpreadsheet({ workbook: initial });
  const view = createWorkbookPresenter(live);
  view.select({ row: 1, column: 0 });
  function target() {
    const { formatRange: range, revision } = view.getSnapshot();
    return { range, revision };
  }
  let copied:
    { appearance: CellAppearance | null; code: NumberFormatCode } | undefined;
  return {
    editor: live,
    presenter: view,
    dispose: () => view.dispose(),
    rules(action: "enable" | "clear" | "reverse" | "stop" | "threshold") {
      const { book, revision } = view.getSnapshot();
      const area = { sheetId, row: 1, column: 0, rows: 3, columns: 2 };
      const current = book.conditions ?? [];
      if (action === "threshold")
        return live.apply(revision, [
          { sheetId, row: 3, column: 1, value: 2000 },
        ]);
      if (action === "enable")
        return live.setConditions(revision, [
          { ...area, expression: "$A2>0.1", appearance: { fill: "#C6F3E2" } },
          {
            ...area,
            expression: "$B2>$B$4",
            appearance: { fill: "#FFE1A8", bold: true },
          },
        ]);
      if (action === "clear") return live.setConditions(revision, []);
      if (action === "reverse")
        return live.setConditions(revision, [...current].reverse());
      return live.setConditions(
        revision,
        current.map((r, i) => (i === 0 ? { ...r, stop: !r.stop } : r)),
      );
    },
    layout(action: "merge" | "unmerge" | number | null) {
      const { selection, range, revision } = view.getSnapshot();
      live.applyLayout(revision, [
        action === "merge"
          ? { kind: "merge", sheetId, ...range }
          : action === "unmerge"
            ? { kind: "unmerge", sheetId, ...selection }
            : {
                kind: "width",
                sheetId,
                column: selection.column,
                pixels: action,
              },
      ]);
    },
    style(appearance: CellAppearance | null) {
      const { revision, range } = target();
      const book = live.getWorkbook();
      const mixed =
        appearance &&
        book.formats?.some(
          (r) =>
            r.appearance !== undefined &&
            r.sheetId === sheetId &&
            r.row < range.row + range.rows &&
            r.column < range.column + range.columns &&
            r.row + r.rows > range.row &&
            r.column + r.columns > range.column,
        );
      if (!mixed)
        return live.applyFormats(revision, [{ sheetId, ...range, appearance }]);
      // Preserve unrelated properties for each target in one undoable edit.
      if (range.rows * range.columns > 1024)
        throw Error("Select up to 1,024 cells to modify existing styles");
      const edits = [];
      for (let row = range.row; row < range.row + range.rows; row++)
        for (
          let column = range.column;
          column < range.column + range.columns;
          column++
        ) {
          const at = { sheetId, row, column };
          const m = mergeAt(book, at);
          if (m) {
            if (
              m.row < range.row ||
              m.column < range.column ||
              m.row + m.rows > range.row + range.rows ||
              m.column + m.columns > range.column + range.columns
            )
              throw Error("Cannot split a merged cell");
            if (m.row !== row || m.column !== column) continue;
          }
          edits.push({
            ...at,
            rows: m?.rows ?? 1,
            columns: m?.columns ?? 1,
            appearance: { ...appearanceAt(book, at), ...appearance },
          });
        }
      live.applyFormats(revision, edits);
    },
    copyStyle() {
      const { book, selection } = view.getSnapshot(),
        at = { sheetId, ...selection };
      copied = {
        code: numberFormatAt(book, at),
        appearance: appearanceAt(book, at) ?? null,
      };
    },
    pasteStyle() {
      if (!copied) throw Error("Copy a style first");
      const { revision, range } = target();
      live.applyFormats(revision, [
        { sheetId, ...range, appearance: copied.appearance },
        { sheetId, ...range, code: copied.code },
      ]);
    },
    change(code: string) {
      const { revision, range } = target();
      live.applyFormats(revision, [
        { sheetId, ...range, code: code as NumberFormatCode },
      ]);
    },
    inspect() {
      const { book, selection } = view.getSnapshot();
      return {
        condition: conditionalStyle(book, { sheetId, ...selection }),
        merged: !!mergeAt(book, { sheetId, ...selection }),
        width: columnWidthAt(book, sheetId, selection.column),
        raw:
          JSON.stringify(readStoredCell(book.sheets[0], selection)) ?? "blank",
        display: projectWorksheet(
          book,
          sheetId,
          selection,
          { ...selection, rows: 1, columns: 1 },
          view.getSnapshot().format,
        ).rows[0].cells[0].text,
        code: numberFormatAt(book, { sheetId, ...selection }),
        appearance: appearanceAt(book, { sheetId, ...selection }),
      };
    },
  };
}
export function formatWorkload(rows: number, unique = 1) {
  function* cells() {
    for (let row = 0; row < rows; row++)
      for (let column = 0; column < 4; column++)
        yield { row, column, value: column === 0 ? 0.125 : row + column };
  }
  const model = session(cells(), 1900);
  const stripes = Array.from({ length: Math.min(rows, unique) }, (_, i) => {
    const row = Math.floor((rows * i) / unique);
    return {
      sheetId,
      row,
      column: 0,
      rows: Math.floor((rows * (i + 1)) / unique) - row,
      columns: 4,
      appearance: { fill: "#e5f0" + (192 + i).toString(16), bold: true },
    };
  });
  return {
    ...model,
    apply: () =>
      model.editor.applyFormats(0, [
        { sheetId, row: 0, column: 0, rows, columns: 4, code: "0.0%" },
        ...stripes,
      ]),
    stats() {
      const ranges = model.editor.getWorkbook().formats ?? [];
      return {
        unique: new Set(ranges.map((r) => r.appearance).filter(Boolean)).size,
        bytes: new TextEncoder().encode(JSON.stringify(ranges)).length,
      };
    },
    jump: (row: number) => model.presenter.select({ row, column: 0 }),
  };
}

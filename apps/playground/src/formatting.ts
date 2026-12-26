import {
  createWorkbook,
  createSpreadsheet,
  createWorkbookPresenter,
  numberFormatAt,
  projectWorksheet,
  readStoredCell,
  type NumberFormatCode,
  type StoredCell,
} from "@dattam/core";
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
  return {
    editor: live,
    presenter: view,
    dispose: () => view.dispose(),
    change(code: string) {
      const { revision, range } = view.getSnapshot();
      live.applyFormats(revision, [
        { sheetId, ...range, code: code as NumberFormatCode },
      ]);
    },
    inspect() {
      const { book, selection } = view.getSnapshot();
      return {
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
      };
    },
  };
}
export function formatWorkload(rows: number) {
  function* cells() {
    for (let row = 0; row < rows; row++)
      for (let column = 0; column < 4; column++)
        yield { row, column, value: column === 0 ? 0.125 : row + column };
  }
  const model = session(cells(), 1900);
  return {
    ...model,
    apply: () =>
      model.editor.applyFormats(0, [
        { sheetId, row: 0, column: 0, rows, columns: 4, code: "0.0%" },
      ]),
    jump: (row: number) => model.presenter.select({ row, column: 0 }),
  };
}

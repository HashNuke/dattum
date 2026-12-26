import { expect, it } from "vitest";
import {
  createAuthoredWorkbook,
  createWorkbook,
  createWorkbookEditor,
  createWorkbookPresenter,
  createWorksheetPivot,
  createWorksheetTables,
  parseAddress,
  type StoredValue,
  type PivotDefinition,
} from "./src/index.js";

const at = (cell: string) => ({ sheetId: "sales", ...parseAddress(cell) });
const area = { range: "B2:E5" };
const sum: PivotDefinition = {
  row: "Region",
  column: "Item",
  value: "Amount",
  aggregate: "sum",
};
function sample(patch: Record<string, StoredValue> = {}) {
  const values: Record<string, StoredValue> = {
    B2: "Region",
    C2: "Item",
    D2: "Active",
    E2: "Amount",
    B3: "East",
    C3: "Tea",
    D3: true,
    E3: { formula: "H1*2" },
    B4: "East",
    C4: "Coffee",
    D4: false,
    E4: 4,
    B5: "West",
    C5: "Tea",
    D5: true,
    E5: 11,
    H1: 2.5,
    ...patch,
  };
  const workbook = createWorkbook([
    {
      id: "sales",
      name: "Sales",
      cells: Object.entries(values).map(([key, value]) => ({
        ...at(key),
        value,
      })),
    },
    { id: "other", name: "Inventory" },
  ]);
  const { editor, entry } = createAuthoredWorkbook({
    source: "new",
    workbook,
    formulas: true,
  });
  const p = createWorkbookPresenter(editor, { entry });
  return { editor, p, entry, workbook };
}
it("groups the full range in sheet order with live formulas, typed filtering and no persisted table", () => {
  const { p, editor, workbook } = sample();
  const pivot = createWorksheetPivot(p, area);
  expect(pivot.range).toBe("B2:E5");
  expect(pivot.records).toBe(3);
  expect(pivot.fields).toEqual([
    { label: "Region", type: "text" },
    { label: "Item", type: "text" },
    { label: "Active", type: "boolean" },
    { label: "Amount", type: "number" },
  ]);
  const report = pivot.refresh(sum);
  expect(report.columns).toEqual(["Coffee", "Tea"]);
  expect(
    report.rows.map((row) => [
      row.key,
      row.cells.map((c) => c.value),
      row.total.value,
    ]),
  ).toEqual([
    ["East", [4, 5], 9],
    ["West", [0, 11], 11],
  ]);
  expect(report.total.value).toBe(20);
  expect(report.total.ids).toEqual(["3", "4", "5"]);
  expect(pivot.choices("Active").values).toEqual([true, false]);
  expect(pivot.choices("Item").values).toEqual(["Tea", "Coffee"]);
  expect(() =>
    pivot.refresh({ ...sum, filter: { field: "Active", equals: "true" } }),
  ).toThrow(/filter/i);
  const filtered = pivot.refresh({
    ...sum,
    filter: { field: "Active", equals: true },
  });
  expect(filtered.total.value).toBe(16);
  expect(pivot.stale(report)).toBe(true);
  expect(pivot.stale(filtered)).toBe(false);
  const detail = pivot.details(filtered, filtered.total);
  expect(detail.total).toBe(2);
  expect(detail.records.map((r) => [r.row, ...r.values])).toEqual([
    [2, "East", "Tea", true, 5],
    [4, "West", "Tea", true, 11],
  ]);
  expect(Object.isFrozen(detail.records[0].values)).toBe(true);
  detail.jump(detail.records[1]);
  expect(p.getSnapshot().range).toEqual({
    row: 4,
    column: 1,
    rows: 1,
    columns: 4,
  });
  expect(pivot.stale(filtered)).toBe(false);
  expect(editor.getWorkbook()).toBe(workbook);
  expect(editor.history().undo).toBe(0);
  pivot.dispose();
});
it("binds a named table by its stable ids and expires even after structural undo", () => {
  const { p } = sample({ E3: 5 });
  const tables = createWorksheetTables(p);
  tables.review({ ...area, name: "Orders" }).create();
  const pivot = createWorksheetPivot(p, { table: "orders" });
  const report = pivot.refresh(sum);
  expect(report.source).toBe("Orders");
  expect(report.total.ids).toEqual(p.getSnapshot().book.tables![0].ids);
  const page = pivot.details(report, report.rows[0].total);
  expect(page.total).toBe(2);
  tables.inspect("Orders").append(["North", "Tea", "false", "9"]);
  expect(pivot.stale(report)).toBe(true);
  p.undo();
  expect(() => pivot.refresh(sum)).toThrow(/source|reopen/i);
  expect(() => page.jump(page.records[0])).toThrow();
  expect(
    createWorksheetPivot(p, { table: "Orders" }).refresh(sum).total.value,
  ).toBe(20);
  p.activate("other");
  expect(() => createWorksheetPivot(p, { table: "Orders" })).toThrow(/sheet/i);
  pivot.dispose();
  tables.dispose();
});
it("keeps typed keys, empty text and missing values distinct and excludes empty measures", () => {
  const { p } = sample({ B3: "", B4: "east", B5: "East", E4: "" });
  p.select(at("B5"));
  p.draft("");
  p.commit();
  const pivot = createWorksheetPivot(p, area);
  const report = pivot.refresh({ ...sum, aggregate: "count" });
  expect(report.total.value).toBe(2);
  expect(report.rows.map((r) => report.label("Region", r.key))).toEqual([
    "(empty text)",
    "east",
    "(blank)",
  ]);
  expect(report.rows[1].total.value).toBe(0);
  expect(pivot.details(report, report.rows[1].total).total).toBe(0);
  expect(report.label("Active", false)).toBe("FALSE");
  expect(
    pivot.refresh({ ...sum, filter: { field: "Item", equals: "Jam" } }).rows,
  ).toHaveLength(0);
});
it("formats sums with a single matching number code and avoids adding rounded values or formatting counts", () => {
  const { p, editor } = sample({ E3: 0.125, E4: 0.125, E5: 0.025 });
  const values = { ...at("E3"), rows: 3, columns: 1 };
  editor.applyFormats(0, [{ ...values, code: "0%" }]);
  const pivot = createWorksheetPivot(p, area);
  const percent = pivot.refresh(sum);
  expect(percent.total.value).toBe(0.275);
  expect(percent.display(percent.total)).toBe("28%");
  const count = pivot.refresh({ ...sum, aggregate: "count" });
  expect(count.display(count.total)).toBe("3");
  editor.applyFormats(1, [{ ...values, code: '"$"#,##0.00' }]);
  expect(pivot.stale(count)).toBe(true);
  const money = pivot.refresh(sum);
  expect(money.display(money.total)).toBe("$0.28");
  editor.applyFormats(2, [{ ...values, rows: 1, code: "0.0%" }]);
  const mixed = pivot.refresh(sum);
  expect(mixed.display(mixed.total)).toBe("0.275");
  expect(money.display(money.total)).toBe("$0.28");
  editor.applyFormats(3, [{ ...values, code: "yyyy-mm-dd" }]);
  const dates = pivot.refresh(sum);
  expect(dates.label("Amount", 2)).toBe("1900-01-02");
  expect(dates.display(dates.total)).toBe("0.275");
});
it("invalidates old IDs on changes outside the source, undo, redo, new refresh or either closure", () => {
  const { p, editor } = sample();
  const pivot = createWorksheetPivot(p, area);
  const report = pivot.refresh(sum);
  const page = pivot.details(report, report.total);
  editor.apply(0, [{ ...at("H1"), value: 5 }]);
  expect(pivot.stale(report)).toBe(true);
  expect(() => pivot.details(report, report.total)).toThrow(/refresh/i);
  expect(() => page.jump(page.records[0])).toThrow(/refresh/i);
  expect(() => pivot.choices("Item")).toThrow(/refresh/i);
  const newer = pivot.refresh(sum);
  expect(newer.total.value).toBe(25);
  p.undo();
  p.redo();
  expect(pivot.stale(newer)).toBe(true);
  const fresh = pivot.refresh(sum);
  expect(() => pivot.details(fresh, report.total)).toThrow();
  const detail = pivot.details(fresh, fresh.total);
  expect(() => detail.jump(page.records[0])).toThrow();
  expect(() => detail.jump({ ...detail.records[0] })).toThrow();
  p.draft("9");
  expect(() => pivot.refresh(sum)).toThrow();
  expect(() => detail.jump(detail.records[0])).toThrow();
  p.cancel();
  expect(pivot.stale(fresh)).toBe(false);
  pivot.dispose();
  pivot.dispose();
  expect(pivot.stale(fresh)).toBe(true);
  expect(() => pivot.refresh(sum)).toThrow();
  const again = createWorksheetPivot(p, area);
  const last = again.refresh(sum);
  p.dispose();
  expect(again.stale(last)).toBe(true);
  expect(() => again.refresh(sum)).toThrow();
  again.dispose();
});
it("rejects ambiguous sources, caches, errors, mixed columns, merges and unauthenticated sessions", () => {
  const { p, editor, workbook } = sample();
  const other = createWorkbookPresenter(createWorkbookEditor(workbook));
  expect(() => createWorksheetPivot(other, area)).toThrow();
  expect(() =>
    createWorksheetPivot(p, { ...area, table: "Orders" } as never),
  ).toThrow();
  expect(() => createWorksheetPivot(p, { range: "B2:C5" })).toThrow(/three/i);
  expect(() => createWorksheetPivot(p, { range: "B2:E6" })).toThrow(/used/i);
  expect(() =>
    createWorksheetPivot(p, { range: "B2:E3" }).refresh({
      ...sum,
      row: "Item",
    }),
  ).toThrow(/distinct/i);
  for (const patch of [
    { E3: { formula: "1+2", cached: 3 } },
    { E3: { formula: "1/0" } },
    { E3: { error: "#VALUE!" } },
    { E4: "4" },
    { C2: "region" },
  ]) {
    const other = sample(patch);
    expect(() => createWorksheetPivot(other.p, area)).toThrow(/E3|E4|C2/);
  }
  editor.applyLayout(0, [{ kind: "merge", ...at("E5"), rows: 1, columns: 2 }]);
  expect(() => createWorksheetPivot(p, area)).toThrow(/merge/i);
});
it("expires after a sheet round trip or detects field drift before refreshing", () => {
  for (const change of ["header", "type", "sheet"]) {
    const { p, editor } = sample();
    const pivot = createWorksheetPivot(p, area);
    const report = pivot.refresh(sum);
    if (change === "sheet") {
      p.activate("other");
      p.activate("sales");
    }
    if (change === "header") editor.apply(0, [{ ...at("B2"), value: "New" }]);
    if (change === "type") {
      for (const key of ["D3", "D4", "D5"]) {
        p.select(at(key));
        p.draft("0");
        p.commit();
      }
    }
    expect(pivot.stale(report)).toBe(true);
    expect(() => pivot.refresh(sum)).toThrow(/source|field|reopen/i);
  }
});
it("bounds distinct filter choices and contributor pages and checks row membership", () => {
  const values: Record<string, StoredValue> = {};
  for (let i = 3; i < 125; i++) {
    values["B" + i] = "Group " + i;
    values["C" + i] = "Tea";
    values["D" + i] = true;
    values["E" + i] = i;
  }
  const { p } = sample(values);
  const pivot = createWorksheetPivot(p, { range: "B2:E124" });
  const report = pivot.refresh(sum);
  const first = pivot.details(report, report.total);
  expect(first.records).toHaveLength(20);
  expect(first.total).toBe(122);
  const last = pivot.details(report, report.total, 120);
  expect(last.records.map((r) => r.values[3])).toEqual([123, 124]);
  expect(() => last.jump(first.records[0])).toThrow();
  expect(pivot.choices("Region").values).toHaveLength(100);
  expect(pivot.choices("Region", 100).values).toHaveLength(22);
  expect(pivot.choices("Region", 100).total).toBe(122);
  for (const offset of [2.4, -1, 123, NaN]) {
    expect(() => pivot.details(report, report.total, offset)).toThrow();
    expect(() => pivot.choices("Region", offset)).toThrow();
  }
  const other = createWorksheetPivot(p, { range: "B2:E124" });
  const outside = other.refresh(sum);
  expect(() => pivot.details(outside, outside.total)).toThrow();
  expect(() => pivot.details(report, outside.total)).toThrow();
});
it("checks synchronous selection callbacks and discards a definition interrupted by a second action", () => {
  const { p } = sample();
  const pivot = createWorksheetPivot(p, area);
  const report = pivot.refresh(sum);
  const page = pivot.details(report, report.total);
  let interrupted = false;
  const nested = {
    ...sum,
    get value() {
      expect(() => pivot.refresh(sum)).toThrow(/progress/i);
      interrupted = true;
      return "Amount";
    },
  };
  expect(pivot.refresh(nested).total.value).toBe(20);
  expect(interrupted).toBe(true);
  expect(() => page.jump(page.records[0])).toThrow();
  const current = pivot.refresh(sum);
  const live = pivot.details(current, current.total);
  const stop = p.subscribe(() => {
    if (p.getSnapshot().band.count === 4) p.activate("other");
  });
  expect(() => live.jump(live.records[0])).toThrow();
  stop();
  p.activate("sales");
  const again = createWorksheetPivot(p, area);
  expect(() =>
    again.refresh({
      ...sum,
      get column() {
        again.dispose();
        return "Item";
      },
    }),
  ).toThrow(/closed|disposed/i);
});
it("checks summary and filter types before returning an empty report and refreshes distinct keys", () => {
  const { p, editor } = sample();
  const pivot = createWorksheetPivot(p, area);
  expect(() =>
    pivot.refresh({
      ...sum,
      value: "Active",
      filter: { field: "Item", equals: "Missing" },
    }),
  ).toThrow(/numeric/i);
  const old = pivot.choices("Item");
  editor.apply(0, [{ ...at("C4"), value: "New" }]);
  pivot.refresh(sum);
  expect(old.values).toEqual(["Tea", "Coffee"]);
  expect(pivot.choices("Item").values).toEqual(["Tea", "New"]);
});
it("remembers a sheet visit hidden by an earlier listener switching back", () => {
  const { p } = sample();
  const back = p.subscribe(() => {
    if (p.getSnapshot().sheetId === "other") p.activate("sales");
  });
  const pivot = createWorksheetPivot(p, area);
  const report = pivot.refresh(sum);
  const page = pivot.details(report, report.total);
  p.activate("sales");
  expect(pivot.stale(report)).toBe(false);
  p.activate("other");
  expect(p.getSnapshot().sheetId).toBe("sales");
  expect(pivot.stale(report)).toBe(true);
  expect(() => page.jump(page.records[0])).toThrow();
  expect(() => pivot.refresh(sum)).toThrow();
  back();
  pivot.dispose();
});
it("takes the sheet locale on each refresh and resolves overlapping formats in order", () => {
  const { p, editor } = sample();
  editor.applyFormats(0, [
    { ...at("E1"), rows: 1048576, columns: 1, code: "0%" },
    { ...at("D3"), rows: 3, columns: 2, code: '"$"#,##0.00' },
    { ...at("E3"), sheetId: "other", rows: 5, columns: 2, code: "0.0%" },
    { ...at("G1"), rows: 30, columns: 2, code: "0.00" },
    { ...at("E3"), rows: 1, columns: 1, appearance: { bold: true } },
  ]);
  const pivot = createWorksheetPivot(p, area);
  const first = pivot.refresh(sum);
  p.formatters.configure("fr-FR");
  expect(pivot.stale(first)).toBe(true);
  const second = pivot.refresh(sum);
  expect(first.display(first.total)).toBe("$20.00");
  const currency = new Intl.NumberFormat("fr-FR", {
    style: "currency",
    currency: "USD",
  });
  expect(second.display(second.total)).toBe(currency.format(20));
  expect(second.label("Amount", 4.5)).toBe(currency.format(4.5));
  editor.applyFormats(1, [
    { ...at("E5"), rows: 1, columns: 1, code: "General" },
  ]);
  const mixed = pivot.refresh(sum);
  expect(mixed.display(mixed.total)).toBe("20");
});
it.each(["sheet", "locale"])(
  "stops a row jump before extending after an interrupted %s change",
  (kind) => {
    const { p } = sample();
    const pivot = createWorksheetPivot(p, area);
    const report = pivot.refresh(sum);
    const page = pivot.details(report, report.total);
    const stop = p.subscribe(() => {
      stop();
      if (kind === "locale") p.formatters.configure("fr-FR");
      else {
        p.activate("other");
        p.activate("sales");
      }
    });
    expect(() => page.jump(page.records[0])).toThrow();
    expect(p.getSnapshot().range).toEqual({
      row: 2,
      column: 1,
      rows: 1,
      columns: 1,
    });
    pivot.dispose();
  },
);

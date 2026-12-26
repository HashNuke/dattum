import { describe, expect, it } from "vitest";
import { SET_CELL_COMMAND } from "@dattam/core";
import { fixture, cases, prepare, check, type Mode } from "./scenarios";

it("replays seeded eight-column data with independent IDs and an empty final field", () => {
  const a = fixture(200, 42);
  expect(a).toEqual(fixture(200, 42));
  expect(a.digest).not.toBe(fixture(200, 43).digest);
  expect(new Set(a.rows.map((r) => r.id)).size).toBe(200);
  expect(a.matrix[0]).toHaveLength(8);
  expect(a.matrix.every((row) => row[7] === "")).toBe(true);
  expect(a.matrix.map((r) => r[1])).not.toEqual(
    a.matrix.map((r) => r[1]).sort(),
  );
});
it.each([
  [0, 42],
  [200, -1],
  [200, 0.5],
  [100001, 1],
])("rejects unsafe row/seed input %i %i", (rows, seed) => {
  expect(() => fixture(rows, seed)).toThrow();
});
for (const mode of ["spreadsheet", "table"] as Mode[]) {
  describe(mode, () => {
    const data = fixture(200, 42);
    for (const spec of cases(mode)) {
      it(`${spec.name} with ${spec.listeners} listeners`, () => {
        const sample = prepare(data, spec);
        const result = sample.execute();
        expect(result.notifications).toBe(spec.listeners * spec.operations);
        expect(check(data, spec, result)).toMatch(/^[a-f0-9]{8}$/);
        expect(check(data, spec, prepare(data, spec).execute())).toBe(
          check(data, spec, result),
        );
        sample.dispose();
        expect(() =>
          check(data, spec, { ...result, notifications: 999 }),
        ).toThrow();
      });
    }
  });
}
it("rejects a fast but incorrect result even outside the edited area", () => {
  const data = fixture(200, 42);
  const spec = cases("spreadsheet")[0];
  const result = prepare(data, spec).execute();
  result.editor.dispatchCommand(SET_CELL_COMMAND, {
    row: 12,
    column: 3,
    value: "wrong",
  });
  expect(() => check(data, spec, result)).toThrow();
});
it.each(["spreadsheet", "table"] as const)(
  "detects corrupted %s storage",
  (mode) => {
    const input = fixture(200, 42);
    const spec = cases(mode)[0];
    const result = prepare(input, spec).execute();
    const state = result.editor.getState();
    const data =
      state.data.kind === "table"
        ? { ...state.data, columns: [...state.data.columns].reverse() }
        : { ...state.data, cells: { ...state.data.cells, I201: "extra" } };
    const corrupt = { ...state, data };
    result.editor.getState = () => corrupt;
    expect(() => check(input, spec, result)).toThrow(/storage/);
  },
);

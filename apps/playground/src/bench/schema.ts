import {
  createSchemaSession,
  validateRecords,
  RESET_SORT_COMMAND,
} from "@dattam/core";

/** Time validation and schema conversion independently of fixture creation and rendering. */
export function schemaWorkload(rows: 200 | 50000 | 100000) {
  const columns = [
    { field: "stock", type: "text", title: "Stock" },
    { field: "active", type: "boolean", title: "Active" },
  ] as const;
  const source = Array.from({ length: rows }, (_, i) => ({
    id: "r" + i,
    stock: String(i),
    active: i % 2 === 0,
  }));
  const invalid = { ...source[0], active: "bad" };
  const timings = { initial: 0, early: 0, late: 0, preview: 0, commit: 0 };
  function time<T>(key: keyof typeof timings, run: () => T) {
    const start = performance.now();
    const result = run();
    timings[key] = performance.now() - start;
    return result;
  }
  const result = time("initial", () => validateRecords(columns, source));
  if (!result.ok) throw Error("Invalid initial data");
  for (const [key, i] of [
    ["early", 0],
    ["late", rows - 1],
  ] as const) {
    const data = source.slice() as unknown[];
    data[i] = { ...invalid, id: source[i].id };
    const rejected = time(key, () => validateRecords(columns, data));
    if (
      rejected.ok ||
      rejected.error.sourceRow !== i ||
      rejected.error.field !== "active"
    )
      throw Error("Incorrect error location");
  }
  const grid = createSchemaSession({ strict: true, columns, rows: source });
  const before = grid.getState();
  const review = time("preview", () =>
    grid.previewColumn({ field: "stock", type: "number", title: "Stock" }),
  );
  if (!review.ok || grid.getState() !== before) throw Error("Invalid preview");
  const revision = time("commit", review.commit);
  const state = grid.getState();
  if (
    revision !== 1 ||
    state.rows.length !== rows ||
    state.rows.some(
      (r, i) =>
        r.stock !== i || r.id !== source[i].id || r.active !== source[i].active,
    )
  )
    throw Error("Conversion mismatch");
  if (!grid.undo() || grid.getState().rows !== before.rows)
    throw Error("Undo mismatch");
  // Test atomic rejection against a live session outside the timed regions.
  const rejectedMigrations: number[] = [];
  for (const index of [0, rows - 1]) {
    const target = { id: source[index].id, field: "stock" };
    if (!grid.setField({ ...target, value: "unknown" }).ok)
      throw Error("Invalid setup");
    const original = grid.getState();
    const invalid = grid.previewColumn({
      field: "stock",
      type: "number",
      title: "Stock",
    });
    if (
      invalid.ok ||
      invalid.rejected !== 1 ||
      invalid.errors[0]?.sourceRow !== index ||
      grid.getState() !== original ||
      !grid.undo() ||
      grid.getState().rows !== before.rows
    )
      throw Error("Rejected migration changed state or history");
    rejectedMigrations.push(index);
  }
  return {
    rejectedMigrations,
    scenario: "schema.validate",
    version: 1,
    rows,
    early: 0,
    late: rows - 1,
    checked: rows,
    revision,
    peakMemoryBytes: null,
    timings,
    perRowUs: (timings.initial * 1000) / rows,
  };
}

/** One headless sort cycle with deterministic repeated keys and stable IDs. */
export function sortWorkload(rows: 200 | 50000 | 100000) {
  const source = Array.from({ length: rows }, (_, i) => ({
    id: String(i),
    stock: (i * 37) % 101,
  }));
  const grid = createSchemaSession({
    strict: true,
    columns: [{ field: "stock", title: "Stock", type: "number" }],
    rows: source,
  });
  function run(direction: "ascending" | "descending" | "reset") {
    const start = performance.now();
    if (direction === "reset")
      grid.dispatchCommand(RESET_SORT_COMMAND, undefined);
    else grid.sort("stock", direction === "descending");
    const elapsed = performance.now() - start;
    const state = grid.getState();
    if (state.revision !== 0 || state.rows.length !== rows)
      throw Error("Sort changed data");
    const seen = new Set<string>();
    state.rows.forEach((r, i) => {
      const previous = state.rows[i - 1];
      const delta = previous ? Number(r.stock) - Number(previous.stock) : 0;
      if (
        seen.has(r.id) ||
        r.stock !== source[Number(r.id)].stock ||
        (direction === "reset"
          ? r.id !== String(i)
          : direction === "ascending"
            ? delta < 0
            : delta > 0) ||
        (previous && !delta && Number(previous.id) > Number(r.id))
      )
        throw Error("Record order mismatch");
      seen.add(r.id);
    });
    return elapsed;
  }
  return {
    scenario: "records.sort",
    version: 1,
    rows,
    checked: rows,
    timings: {
      ascending: run("ascending"),
      descending: run("descending"),
      reset: run("reset"),
    },
  };
}

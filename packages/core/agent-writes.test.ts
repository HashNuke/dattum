import { it, expect, vi } from "vitest";
import {
  createWorkbook,
  createSpreadsheet,
  createDataGrid,
  createAgentWriter,
} from "./src/index.js";
const table = {
  id: "orders",
  sheetId: "s",
  fields: ["Units", "Amount"],
  row: 0,
  column: 0,
  rows: 1,
};
const access = {
  actor: "Jo",
  version: () => 0,
  field: () => true,
  row: () => true,
  write: () => true,
};
function sales() {
  return createSpreadsheet({
    workbook: createWorkbook([
      {
        id: "s",
        name: "Sales",
        cells: [table.fields, [2, 9]].flatMap((line, row) =>
          line.map((value, column) => ({ row, column, value })),
        ),
      },
    ]),
  });
}
function proposal() {
  return {
    version: 1 as const,
    transactionId: "correct",
    baseRevision: 0,
    operations: [
      { row: 1, field: "Units", expected: 2, value: 4 },
      { row: 1, field: "Amount", expected: 9, value: 18 },
    ],
  };
}
it("binds two reviewed values, commits and undoes once, and replays without rewriting", () => {
  const editor = sales(),
    audit = vi.fn();
  const client = createAgentWriter({ editor, table }, { ...access, audit });
  const request = proposal(),
    p = client.preview(request);
  if (!p.ok || p.code !== "review") throw Error();
  expect(p.changes).toEqual(request.operations);
  request.operations[0].value = 100;
  expect(client.preview(request)).toMatchObject({ code: "id_reused" });
  expect(client.commit(p.token)).toMatchObject({
    code: "accepted",
    revision: 1,
  });
  expect(editor.undo()).toBe(true);
  expect(editor.undo()).toBe(false);
  expect(client.preview(proposal())).toMatchObject({
    code: "replayed",
    revision: 1,
  });
  expect(client.commit(p.token)).toMatchObject({
    code: "replayed",
    revision: 1,
  });
  expect(editor.getChangeRevision()).toBe(2);
  expect(audit).toHaveBeenCalledWith({
    actor: "Jo",
    transactionId: "correct",
    outcome: "accepted",
  });
});
it("denies by default and rejects whole stale, cancelled, expired or revoked batches", () => {
  const editor = sales();
  expect(
    createAgentWriter(
      { editor, table },
      { ...access, write: undefined },
    ).preview(proposal()),
  ).toEqual({ ok: false, code: "permission_denied" });
  for (const code of ["permission_denied", "expired", "cancel", "conflict"]) {
    let now = 0,
      version = 0;
    const client = createAgentWriter(
      { editor, table },
      { ...access, version: () => version, now: () => now },
    );
    const p = client.preview(proposal());
    if (!p.ok || p.code !== "review") throw Error();
    if (code === "permission_denied") version++;
    if (code === "expired") now = 60001;
    if (code === "cancel") client.cancel(p.token);
    if (code === "conflict")
      editor.apply(0, [{ sheetId: "s", row: 1, column: 1, value: 20 }]);
    expect(client.commit(p.token)).toEqual({
      ok: false,
      code: code === "cancel" ? "expired" : code,
    });
    expect(editor.getChangeRevision()).toBe(code === "conflict" ? 1 : 0);
  }
});
it("rejects malformed, unauthorized and out of range requests before exposing a diff", () => {
  const client = createAgentWriter(
    { editor: sales(), table },
    { ...access, field: (name) => name !== "Amount" },
  );
  expect(client.preview(proposal())).toEqual({
    ok: false,
    code: "permission_denied",
  });
  for (const extra of [
    { row: 0 },
    { row: 2 },
    { formula: "=1" },
    { expected: 22 },
    { field: "missing" },
  ]) {
    const r = proposal();
    r.operations = [{ ...r.operations[0], ...extra }];
    expect(client.preview(r).ok).toBe(false);
  }
});
it("strict corrections validate canonical values, recheck access and keep stable IDs", () => {
  const grid = createDataGrid({
    strict: true,
    columns: [{ field: "stock", title: "Stock", type: "number" }],
    rows: [{ id: "p1", stock: 10 }],
  });
  const client = createAgentWriter({ grid }, access);
  const request = {
    ...proposal(),
    operations: [{ row: "p1", field: "stock", expected: 10, value: 12 }],
  };
  expect(
    client.preview({
      ...request,
      operations: [{ ...request.operations[0], value: "12" }],
    }),
  ).toEqual({ ok: false, code: "validation_failed" });
  const p = client.preview(request);
  if (!p.ok || p.code !== "review") throw Error();
  expect(client.commit(p.token)).toMatchObject({ code: "accepted" });
  expect(grid.getField({ id: "p1", field: "stock" })).toBe(12);
});
it("checks policy after the final host validator and survives shared preview eviction", () => {
  const editor = sales();
  let version = 0;
  const client = createAgentWriter(
    { editor, table },
    { ...access, version: () => version },
  );
  const first = client.preview(proposal());
  if (first.code !== "review") throw Error();
  for (let i = 0; i < 17; i++)
    client.preview({ ...proposal(), transactionId: "other-" + i });
  expect(client.commit(first.token)).toMatchObject({ code: "accepted" });
  editor.undo();
  const p = client.preview({
    ...proposal(),
    baseRevision: 2,
    transactionId: "last",
  });
  if (p.code !== "review") throw Error();
  let calls = 0;
  editor.registerValidator(() => {
    if (++calls === 2) version++;
    return [];
  });
  expect(client.commit(p.token)).toMatchObject({ code: "permission_denied" });
  expect(editor.getChangeRevision()).toBe(2);
});
it("denies invalid policy versions and clocks", () => {
  const editor = sales();
  expect(
    createAgentWriter(
      { editor, table },
      { ...access, version: () => true as unknown as number },
    ).preview(proposal()).ok,
  ).toBe(false);
  let now = 0;
  const client = createAgentWriter(
    { editor, table },
    { ...access, now: () => now },
  );
  const p = client.preview(proposal());
  if (p.code !== "review") throw Error();
  now = NaN;
  expect(client.commit(p.token).ok).toBe(false);
});
it("removes the approval guard from subsequent host edits during notification", () => {
  const editor = sales(),
    client = createAgentWriter({ editor, table }, access);
  const p = client.preview(proposal());
  if (p.code !== "review") throw Error();
  editor.subscribeChanges((event) => {
    if (event.revision === 1)
      editor.apply(1, [{ sheetId: "s", row: 1, column: 1, value: 20 }]);
  });
  client.commit(p.token);
  expect(editor.getChangeRevision()).toBe(2);
});

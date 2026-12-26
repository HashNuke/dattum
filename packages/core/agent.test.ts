import { it, expect, vi } from "vitest";
import {
  createWorkbook,
  createSpreadsheet,
  createAgentReader,
  type StoredValue,
} from "./src/index.js";
const access = {
  actor: "analyst",
  version: () => 1,
  field: (name: string) => name !== "Price",
  row: (_row: number) => true,
};
const table = {
  id: "orders",
  sheetId: "sales",
  row: 0,
  column: 0,
  rows: 4,
  fields: ["Region", "Amount", "Price"],
};
const group = {
  version: 1,
  revision: 0,
  groupBy: "Region",
  sum: "Amount",
  limit: 10,
} as const;
const read = { version: 1, revision: 0, fields: ["Amount"], limit: 2 } as const;
const data = [
  ["East", 9, 4.5],
  ["East", 6, 6],
  ["West", 13.5, 4.5],
  ["West", 12, 6],
];
function book(values: StoredValue[][] = data) {
  return createSpreadsheet({
    workbook: createWorkbook([
      {
        id: "sales",
        name: "Sales",
        cells: [table.fields, ...values].flatMap((line, row) =>
          line.map((value, column) => ({ row, column, value })),
        ),
      },
    ]),
  });
}
it("reads authorized committed literals with typed grouping, pages and bounded detail", async () => {
  const editor = book(),
    client = createAgentReader(editor, table, access);
  expect(client.describe()).toMatchObject({
    fields: ["Region", "Amount"],
    revision: 0,
  });
  expect(await client.query(group)).toMatchObject({
    ok: true,
    rows: [
      { key: "West", total: 25.5 },
      { key: "East", total: 15 },
    ],
    truncated: false,
  });
  const first = await client.readRange(read);
  expect(first).toMatchObject({
    ok: true,
    rows: [
      { row: 1, values: [9] },
      { row: 2, values: [6] },
    ],
    truncated: true,
  });
  if (!first.ok) throw Error();
  expect(
    await client.readRange({ ...read, cursor: first.cursor }),
  ).toMatchObject({
    rows: [
      { row: 3, values: [13.5] },
      { row: 4, values: [12] },
    ],
    truncated: false,
  });
  expect(
    await client.readRange({
      ...read,
      where: { field: "Region", equals: "West" },
    }),
  ).toMatchObject({ rows: [{ row: 3 }, { row: 4 }] });
  editor.apply(0, [{ sheetId: "sales", row: 1, column: 1, value: 18 }]);
  expect(await client.query(group)).toMatchObject({
    code: "revision_unavailable",
  });
  expect(
    await client.readRange({ ...read, revision: 1, cursor: first.cursor }),
  ).toMatchObject({ code: "stale_cursor" });
  expect(await client.query({ ...group, revision: 1 })).toMatchObject({
    rows: [{ total: 25.5 }, { total: 24 }],
  });
});
it("checks policy before counts, rejects foreign pages and unsupported requests", async () => {
  let version = 0;
  const policy = {
    ...access,
    row: (r: number) => r !== 1,
    version: () => version,
  };
  const editor = book(),
    client = createAgentReader(editor, table, policy);
  expect(await client.query(group)).toMatchObject({
    rows: [{ total: 25.5 }, { total: 6 }],
  });
  expect(await client.query({ ...group, sum: "Price" })).toEqual({
    ok: false,
    code: "permission_denied",
  });
  expect(await client.query({ ...group, sql: "anything" })).toMatchObject({
    code: "unsupported_query",
  });
  const first = await client.readRange(read);
  if (!first.ok) throw Error();
  const page = { ...read, cursor: first.cursor };
  expect(
    await createAgentReader(editor, table, policy).readRange(page),
  ).toMatchObject({ code: "stale_cursor" });
  expect(await client.readRange({ ...page, fields: ["Region"] })).toMatchObject(
    { code: "stale_cursor" },
  );
  version++;
  expect(await client.readRange(page)).toMatchObject({ code: "stale_cursor" });
});
it("skips nonnumeric amounts, rejects derived reads and excludes denied rows before inspection", async () => {
  const editor = book([
    [false, 0],
    ["false", "10"],
    [true],
    [true, { formula: "A1", cached: 88 }],
  ]);
  expect(
    await createAgentReader(editor, table, access).query(group),
  ).toMatchObject({ code: "derived_unavailable" });
  const client = createAgentReader(editor, table, {
    ...access,
    row: (r) => r < 4,
  });
  expect(await client.query(group)).toMatchObject({
    skipped: 2,
    rows: [{ key: false, total: 0 }],
  });
  editor.apply(0, [{ sheetId: "sales", row: 0, column: 1, value: "Price" }]);
  expect(await client.query({ ...group, revision: 1 })).toMatchObject({
    code: "invalid_binding",
  });
});
it("fails closed on broken policy and bounded work", async () => {
  const editor = book();
  for (const field of [
    async () => true,
    () => {
      throw Error("private");
    },
  ]) {
    const client = createAgentReader(editor, table, {
      ...access,
      field: field as unknown as () => boolean,
    });
    expect(await client.query(group)).toEqual({
      ok: false,
      code: "permission_denied",
    });
  }
  for (const limits of [{ cells: 3 }, { groups: 1 }, { bytes: 10 }]) {
    expect(
      await createAgentReader(editor, table, access, limits).query(group),
    ).toMatchObject({ code: "budget_exceeded" });
  }
});
it("cancels or rejects obsolete scans at a yield boundary", async () => {
  const editor = book(),
    abort = new AbortController();
  const tick = vi.fn(async () => abort.abort());
  const client = createAgentReader(editor, table, access, {
    yieldEvery: 1,
    yieldTask: tick,
  });
  expect(await client.query(group, abort.signal)).toMatchObject({
    code: "cancelled",
  });
  expect(tick).toHaveBeenCalledOnce();
  tick.mockImplementationOnce(async () => {
    editor.apply(0, [{ sheetId: "sales", row: 2, column: 1, value: 0 }]);
  });
  expect(await client.query(group)).toMatchObject({
    code: "revision_unavailable",
  });
});
it("never issues partial totals after broken row or version checks", async () => {
  for (const policy of [
    {
      ...access,
      row: (r: number) => {
        if (r === 2) throw Error();
        return true;
      },
    },
    { ...access, row: async () => false },
    {
      ...access,
      version: async () => {
        throw Error();
      },
    },
  ]) {
    const client = createAgentReader(book(), table, policy as typeof access);
    expect(await client.query(group)).toEqual({
      ok: false,
      code: "permission_denied",
    });
  }
});
it("does not read the next page early and refuses amplified projections", async () => {
  const client = createAgentReader(
    book([
      [1, 1],
      [2, 2],
      [3, { formula: "A1" }],
    ]),
    table,
    access,
  );
  const page = await client.readRange(read);
  expect(page).toMatchObject({ ok: true, truncated: true });
  expect(
    await client.readRange({ ...read, fields: ["Amount", "Amount"] }),
  ).toMatchObject({ code: "unsupported_query" });
});
